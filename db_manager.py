# -*- coding: utf-8 -*-
"""
db_manager.py
Менеджер базы данных с кэшированием в памяти и нормализованной структурой.
Использует SQLite для хранения данных (быстрое чтение/запись, поддержка связей).
"""
import atexit
import os
import sqlite3
import time
from contextlib import contextmanager
from datetime import datetime

import pandas as pd
from typing import Optional, Dict

from app_logging import get_logger

logger = get_logger("db_manager")

# Сколько резервных копий БД хранить (с меткой времени).
BACKUP_KEEP = 5

# Таймаут ожидания разблокировки БД (мс).
BUSY_TIMEOUT_MS = 3000

# Параметры повторного выполнения записи при блокировке БД другим процессом.
# busy_timeout уже ждёт BUSY_TIMEOUT_MS на каждой попытке, поэтому число
# повторов небольшим: иначе интерфейс «замирал» бы на десятки секунд.
WRITE_MAX_RETRIES = 3
WRITE_RETRY_DELAY = 0.2  # секунды, базовая задержка между попытками

# Нормализованная структура БД (колонки для DataFrame-представления)
WORKS_COLS = ['id', 'name', 'unit', 'price_1', 'price_2']
MATERIALS_COLS = ['id', 'name', 'unit', 'price_1', 'price_2']
WORK_MATERIALS_COLS = ['work_id', 'material_id', 'consumption_1', 'consumption_2', 'round_up']
# Справочник цен из сплит-формы (цены без НДС и с НДС 22%)
SPLIT_PRICES_COLS = ['id', 'code', 'name', 'unit', 'price_no_vat', 'price_vat',
                     'kind', 'group_code', 'group_name']

# Старый формат (для миграции и совместимости)
LEGACY_COLS = ['Работа', 'Ед_изм_раб', 'Материал', 'Ед_изм',
               'Расход_1', 'Цена_мат_1', 'Цена_раб_1',
               'Расход_2', 'Цена_мат_2', 'Цена_раб_2']


def _sql_value(value):
    """Приводит значение pandas/numpy к типу, который принимает sqlite3.

    ``sqlite3`` не умеет привязывать ``numpy.int64`` («datatype mismatch»),
    поэтому значения из DataFrame/Series конвертируются в обычные Python-типы.
    """
    if isinstance(value, float):
        return float(value)
    if isinstance(value, int):
        return int(value)
    if hasattr(value, "item"):  # numpy scalar
        try:
            return value.item()
        except (ValueError, AttributeError):
            return value
    return value


def _is_network_path(path: str) -> bool:
    """Определяет, расположен ли путь на сетевом ресурсе (UNC/сетевой диск).

    WAL-режим SQLite плохо работает на сетевых файловых системах (SMB/NFS):
    блокировки не гарантируются, возможна порча файла. При обнаружении сети
    вызывающий код переключает журнал на ``DELETE``.

    Args:
        path (str): проверяемый путь (файл или папка).

    Returns:
        bool: True для UNC-пути (``\\\\server\\share``) или сетевого диска.
    """
    if not path:
        return False
    try:
        norm = os.path.abspath(path)
    except OSError:
        return False
    # UNC-путь: \\server\share\...
    if norm.startswith("\\\\") or norm.startswith("//"):
        return True
    if os.name == "nt":
        try:
            import ctypes
            drive = os.path.splitdrive(norm)[0]
            if not drive:
                return False
            # DRIVE_REMOTE == 4
            return ctypes.windll.kernel32.GetDriveTypeW(drive + "\\") == 4
        except Exception:
            return False
    return False


def _safe_float(value, default: float = 0.0) -> float:
    """Безопасно приводит значение ячейки к float.

    В отличие от ``float(...)`` не падает на нечисловом тексте (например,
    «договорная» в колонке цены): возвращает ``default``. Поддерживает
    запятую как десятичный разделитель и неразрывный пробел.

    Args:
        value: значение ячейки Excel (число, строка, None, NaN).
        default (float): значение при неудачном преобразовании.

    Returns:
        float: число или ``default``.
    """
    if value is None:
        return default
    try:
        if pd.isna(value):
            return default
    except (TypeError, ValueError):
        pass
    if isinstance(value, (int, float)):
        return float(value)
    s = str(value).strip().replace('\xa0', '').replace(' ', '').replace(',', '.')
    if s in ('', '-', '—', 'nan', 'none'):
        return default
    try:
        return float(s)
    except (TypeError, ValueError):
        return default


class DatabaseManager:
    """Менеджер базы данных на основе SQLite с кэшированием в памяти.
    
    Обеспечивает хранение работ, материалов и связей между ними в нормализованной
    структуре. Данные кэшируются в pandas DataFrame для быстрого доступа,
    а при изменении флагов dirty автоматически сохраняются в SQLite.
    
    Поддерживает миграцию из legacy-формата Excel (.xlsx) в SQLite.
    
    Attributes:
        db_folder (str): путь к папке с базой данных.
        db_filename (str): имя файла базы (без расширения).
        sqlite_path (str): полный путь к SQLite-файлу.
        legacy_path (str): полный путь к legacy Excel-файлу.
        works_cache (pd.DataFrame): кэш таблицы работ.
        materials_cache (pd.DataFrame): кэш таблицы материалов.
        work_materials_cache (pd.DataFrame): кэш таблицы связей.
        works_dirty (bool): флаг изменений в кэше работ.
        materials_dirty (bool): флаг изменений в кэше материалов.
        work_materials_dirty (bool): флаг изменений в кэше связей.
        conn (sqlite3.Connection): соединение с SQLite.
    """

    def __init__(self, db_folder: str, db_filename: str = 'smeta_db'):
        """Инициализирует менеджер базы данных.
        
        Args:
            db_folder (str): путь к папке, где хранятся файлы базы данных.
            db_filename (str): имя базы данных (без расширения). По умолчанию 'smeta_db'.
        """
        self.db_folder = db_folder
        self.db_filename = db_filename

        # Убираем расширение если оно есть
        clean_name = db_filename.replace('.xlsx', '').replace('.parquet', '').replace('.db', '')

        self.sqlite_path = os.path.join(db_folder, f'{clean_name}.db')
        self.legacy_path = os.path.join(db_folder, f'{clean_name}.xlsx')

        # Кэш в памяти
        self.works_cache: Optional[pd.DataFrame] = None
        self.materials_cache: Optional[pd.DataFrame] = None
        self.work_materials_cache: Optional[pd.DataFrame] = None
        self.split_prices_cache: Optional[pd.DataFrame] = None

        # Флаги изменений (dirty flags)
        self.works_dirty = False
        self.materials_dirty = False
        self.work_materials_dirty = False
        self.split_prices_dirty = False

        # Реестр ожидающих записи операций по каждой таблице.
        # Позволяет писать на диск только реально изменённые строки, не
        # перезаписывая чужие правки (многопользовательский режим на одном
        # файле БД). Формат:
        #   {'insert': {key: row_dict}, 'update': {key: row_dict},
        #    'delete': set(keys)}
        # Ключ — id для works/materials/split_prices, кортеж
        # (work_id, material_id) для work_materials.
        self._pending = {
            'works': {'insert': {}, 'update': {}, 'delete': set()},
            'materials': {'insert': {}, 'update': {}, 'delete': set()},
            'work_materials': {'insert': {}, 'update': {}, 'delete': set()},
            'split_prices': {'insert': {}, 'update': {}, 'delete': set()},
        }

        # Локальная копия счётчика изменений БД (meta.rev). Используется для
        # обнаружения внешних изменений другим экземпляром программы.
        self._local_rev = 0

        # Глубина пакета (batch): >0 — откладывать запись на диск
        self._batch_depth = 0

        # Был ли бэкап создан после последнего изменения (для flush).
        # Ставится при записи через _persist() → _save_to_sqlite().
        # Сбрасывается после успешного бэкапа.
        self._dirty_since_backup = False

        # Индексы «имя → позиция» для быстрого поиска без полного скана
        # DataFrame. Строятся лениво, сбрасываются при любой мутации кэша.
        self._works_index = None
        self._materials_index = None

        # Подключаемся к SQLite
        # ВАЖНО: connect() сразу создаёт файл, поэтому факт существования БД
        # фиксируем ДО подключения — иначе миграция из Excel никогда не
        # запускалась бы (файл .db уже «существует» пустым).
        self._sqlite_existed = os.path.exists(self.sqlite_path)
        self.conn = sqlite3.connect(self.sqlite_path)
        # Сетевое расположение: WAL на SMB/NFS ненадёжен — используем DELETE.
        self.is_network_db = _is_network_path(self.sqlite_path)
        if self.is_network_db:
            logger.warning(
                "База данных на сетевом ресурсе (%s): журнал переключён на DELETE, "
                "WAL отключён. Возможна ограниченная параллельная работа.",
                self.sqlite_path)
            self.conn.execute("PRAGMA journal_mode=DELETE")
        else:
            self.conn.execute("PRAGMA journal_mode=WAL")
        self.conn.execute(f"PRAGMA busy_timeout={BUSY_TIMEOUT_MS}")
        self.conn.execute("PRAGMA synchronous=NORMAL")
        self.conn.execute("PRAGMA foreign_keys=ON")

        # SQLite встроенная lower() НЕ обрабатывает Unicode (кириллицу).
        # Переопределяем её через Python — корректно работает с любым Unicode.
        self.conn.create_function("lower", 1, lambda s: s.lower() if isinstance(s, str) else s)

        # Регистрируем автоматическое закрытие БД при выходе из процесса
        atexit.register(self._close_at_exit)

        # Загружаем или создаём БД
        self._init_db()

    def _init_db(self):
        """Инициализирует базу данных: ищет существующую SQLite или мигрирует с Excel.
        
        Алгоритм:
            1. Если SQLite-файл существует — загружает данные из него.
            2. Иначе ищет legacy Excel-файл и выполняет миграцию.
            3. Если ничего не найдено — создаёт пустую базу данных.
        """
        # 1. Если SQLite уже существовал — просто загружаем данные
        if self._sqlite_existed:
            self._load_from_sqlite()
            return

        # 2. Ищем Excel-файл для миграции
        if os.path.exists(self.legacy_path):
            self._migrate_from_excel()
            return

        # 3. Создаём пустую БД
        self._create_empty_db()

    def _create_tables(self):
        """Создаёт таблицы SQLite (works, materials, work_materials, split_prices), если они не существуют.
        
        Таблицы:
            - works: работы с id, name, unit, price_1, price_2
            - materials: материалы с id, name, unit, price_1, price_2
            - work_materials: связи между работами и материалами с FK и CASCADE
            - split_prices: справочник цен из сплит-формы (цены без НДС и с НДС 22%)
        """
        self.conn.executescript("""
            CREATE TABLE IF NOT EXISTS works (
                id INTEGER PRIMARY KEY,
                name TEXT NOT NULL,
                unit TEXT,
                price_1 REAL DEFAULT 0.0,
                price_2 REAL DEFAULT 0.0
            );

            CREATE TABLE IF NOT EXISTS materials (
                id INTEGER PRIMARY KEY,
                name TEXT NOT NULL,
                unit TEXT,
                price_1 REAL DEFAULT 0.0,
                price_2 REAL DEFAULT 0.0
            );

            CREATE TABLE IF NOT EXISTS work_materials (
                work_id INTEGER NOT NULL,
                material_id INTEGER NOT NULL,
                consumption_1 REAL DEFAULT 0.0,
                consumption_2 REAL DEFAULT 0.0,
                round_up INTEGER DEFAULT 0,
                PRIMARY KEY (work_id, material_id),
                FOREIGN KEY (work_id) REFERENCES works(id) ON DELETE CASCADE,
                FOREIGN KEY (material_id) REFERENCES materials(id) ON DELETE CASCADE
            );

            CREATE TABLE IF NOT EXISTS split_prices (
                id INTEGER PRIMARY KEY,
                code TEXT,
                name TEXT NOT NULL,
                unit TEXT,
                price_no_vat REAL DEFAULT 0.0,
                price_vat REAL DEFAULT 0.0,
                kind TEXT,
                group_code TEXT,
                group_name TEXT
            );

            CREATE TABLE IF NOT EXISTS meta (
                key TEXT PRIMARY KEY,
                value TEXT
            );

            CREATE INDEX IF NOT EXISTS idx_works_name ON works(name);
            CREATE INDEX IF NOT EXISTS idx_materials_name ON materials(name);
            CREATE INDEX IF NOT EXISTS idx_wm_work ON work_materials(work_id);
            CREATE INDEX IF NOT EXISTS idx_wm_material ON work_materials(material_id);
            CREATE INDEX IF NOT EXISTS idx_split_code ON split_prices(code);
            CREATE INDEX IF NOT EXISTS idx_split_kind ON split_prices(kind);
        """)

    def _ensure_work_materials_pk(self):
        """Гарантирует PRIMARY KEY (work_id, material_id) у таблицы связей.

        В ранних версиях программы таблица ``work_materials`` создавалась без
        составного первичного ключа. ``CREATE TABLE IF NOT EXISTS`` не меняет
        уже существующую таблицу, поэтому дельта-запись через
        ``INSERT ... ON CONFLICT(work_id, material_id)`` падала с ошибкой
        «ON CONFLICT clause does not match any PRIMARY KEY or UNIQUE
        constraint». Если ключ отсутствует, таблица пересоздаётся с корректной
        схемой; данные сохраняются, а дубликаты пар (work_id, material_id)
        схлопываются в одну строку.
        """
        for _seq, name, _uniq, _origin, _partial in self.conn.execute(
                "PRAGMA index_list('work_materials')").fetchall():
            cols = [r[2] for r in self.conn.execute(
                f"PRAGMA index_info('{name}')").fetchall()]
            if cols == ['work_id', 'material_id']:
                return  # первичный/уникальный ключ уже корректный

        logger.warning(
            "Миграция схемы: у таблицы work_materials отсутствует "
            "PRIMARY KEY (work_id, material_id) — пересоздание таблицы")
        # PRAGMA foreign_keys применяется только вне открытой транзакции.
        self.conn.commit()
        self.conn.execute("PRAGMA foreign_keys=OFF")
        try:
            self.conn.execute("""
                CREATE TABLE work_materials_new (
                    work_id INTEGER NOT NULL,
                    material_id INTEGER NOT NULL,
                    consumption_1 REAL DEFAULT 0.0,
                    consumption_2 REAL DEFAULT 0.0,
                    round_up INTEGER DEFAULT 0,
                    PRIMARY KEY (work_id, material_id),
                    FOREIGN KEY (work_id) REFERENCES works(id) ON DELETE CASCADE,
                    FOREIGN KEY (material_id) REFERENCES materials(id) ON DELETE CASCADE
                )""")
            # GROUP BY схлопывает дубликаты пар, OR IGNORE — страховка.
            self.conn.execute("""
                INSERT OR IGNORE INTO work_materials_new
                    (work_id, material_id, consumption_1, consumption_2, round_up)
                SELECT work_id, material_id, consumption_1, consumption_2, round_up
                FROM work_materials
                GROUP BY work_id, material_id""")
            self.conn.execute("DROP TABLE work_materials")
            self.conn.execute("ALTER TABLE work_materials_new RENAME TO work_materials")
            self.conn.execute("CREATE INDEX IF NOT EXISTS idx_wm_work ON work_materials(work_id)")
            self.conn.execute("CREATE INDEX IF NOT EXISTS idx_wm_material ON work_materials(material_id)")
            self.conn.commit()
        finally:
            self.conn.execute("PRAGMA foreign_keys=ON")

    def _try_delete_invalid_rows(self, table: str, where: str, params=()):
        """Пытается удалить из БД строки с некорректным ключом (best-effort).

        Кэш уже очищен в памяти, поэтому ошибка удаления (например, FK-несоответствие)
        не должна прерывать загрузку — она лишь фиксируется в логе.

        Args:
            table (str): имя таблицы.
            where (str): SQL-условие отбора удаляемых строк.
            params (tuple): параметры для подстановки в ``where``.
        """
        try:
            self.conn.execute(f"DELETE FROM {table} WHERE {where}", tuple(params))
            self.conn.commit()
        except sqlite3.Error:
            logger.exception(
                "Не удалось удалить повреждённые строки из %s (where: %s)",
                table, where)

    def _delete_rows_by_key(self, table: str, column: str, values):
        """Удаляет строки, у которых ключевая колонка равна одному из значений.

        В отличие от условия вида ``WHERE id`` (любое ненулевое значение истинно
        и удаляет ВСЮ таблицу) здесь перечисляются конкретные повреждённые
        значения. NULL обрабатывается отдельным предикатом ``IS NULL``, потому
        что ``IN (NULL)`` в SQL никогда не срабатывает.

        Args:
            table (str): имя таблицы.
            column (str): имя ключевой колонки (``id``, ``work_id``, ...).
            values (iterable): повреждённые значения ключа.
        """
        values = list(values)
        if not values:
            return
        real = []
        has_null = False
        for v in values:
            try:
                if v is None or pd.isna(v):
                    has_null = True
                    continue
            except (TypeError, ValueError):
                pass
            # numpy-скаляры sqlite3 не принимает как параметры — приводим к Python.
            item = getattr(v, "item", None)
            if callable(item):
                try:
                    v = item()
                except (ValueError, AttributeError):
                    pass
            real.append(v)
        if has_null:
            self._try_delete_invalid_rows(table, f"{column} IS NULL")
        if not real:
            return
        placeholders = ",".join("?" * len(real))
        self._try_delete_invalid_rows(table, f"{column} IN ({placeholders})", real)

    def _delete_invalid_links(self, pairs):
        """Удаляет повреждённые связи по конкретным парам (work_id, material_id).

        Args:
            pairs (list[tuple]): пары ключей, одну или обе части которых
                нельзя привести к числу (в т.ч. None).
        """
        for work_id, material_id in pairs:
            conds, params = [], []
            if work_id is None or pd.isna(work_id):
                conds.append("work_id IS NULL")
            else:
                conds.append("work_id = ?")
                params.append(work_id)
            if material_id is None or pd.isna(material_id):
                conds.append("material_id IS NULL")
            else:
                conds.append("material_id = ?")
                params.append(material_id)
            self._try_delete_invalid_rows(
                'work_materials', " AND ".join(conds), params)

    def _normalize_id_cache(self, table: str):
        """Приводит колонку ``id`` кэша к целому и убирает строки без id.

        В повреждённой/старой базе могут оказаться строки с NULL/нечисловым
        ``id``. Первичный ключ их не допускает, а интерфейс падает при попытке
        ``int(row['id'])``. Такие строки — мусор, на который не могут ссылаться
        связи, поэтому они отбрасываются из кэша и удаляются из самой БД.

        Args:
            table (str): имя таблицы-кэша (``works``, ``materials``,
                ``split_prices``).
        """
        attr = f'{table}_cache'
        cache = getattr(self, attr, None)
        if cache is None or 'id' not in cache.columns:
            return
        ids = pd.to_numeric(cache['id'], errors='coerce')
        bad = ids.isna()
        if bad.any():
            logger.warning(
                "Таблица %s: отброшено строк без корректного id — %d",
                table, int(bad.sum()))
            bad_values = cache.loc[bad, 'id'].tolist()
            cache = cache[~bad].copy()
            # Удаляем ТОЛЬКО повреждённые строки: условие `WHERE id` в SQL
            # истинно для любого ненулевого id и стирало всю таблицу.
            self._delete_rows_by_key(table, 'id', bad_values)
        if not cache.empty:
            cache['id'] = pd.to_numeric(cache['id'], errors='coerce').astype('int64')
        setattr(self, attr, cache)

    def _normalize_link_keys(self):
        """Приводит ключи связей к целому и убирает строки без валидного ключа."""
        cache = self.work_materials_cache
        if cache is None or cache.empty:
            return
        wid = pd.to_numeric(cache['work_id'], errors='coerce')
        mid = pd.to_numeric(cache['material_id'], errors='coerce')
        bad = wid.isna() | mid.isna()
        if bad.any():
            logger.warning(
                "work_materials: отброшено связей без корректного ключа — %d",
                int(bad.sum()))
            bad_pairs = list(zip(cache.loc[bad, 'work_id'].tolist(),
                                 cache.loc[bad, 'material_id'].tolist()))
            cache = cache[~bad].copy()
            self._delete_invalid_links(bad_pairs)
        if not cache.empty:
            cache['work_id'] = pd.to_numeric(cache['work_id'], errors='coerce').astype('int64')
            cache['material_id'] = pd.to_numeric(cache['material_id'], errors='coerce').astype('int64')
        self.work_materials_cache = cache

    def _load_from_sqlite(self):
        """Загружает данные из SQLite в кэш в памяти.
        
        Создаёт таблицы (если не существуют), читает все три таблицы в DataFrame
        и приводит числовые колонки к корректным типам.
        """
        self._create_tables()

        # Миграция: добавляем колонку round_up, если её нет (для старых БД)
        try:
            self.conn.execute("ALTER TABLE work_materials ADD COLUMN round_up INTEGER DEFAULT 0")
        except sqlite3.OperationalError:
            logger.debug("Колонка round_up уже существует")

        # Миграция схемы: у связей должен быть PK (work_id, material_id).
        self._ensure_work_materials_pk()

        # Читаем таблицы
        self.works_cache = pd.read_sql_query("SELECT * FROM works", self.conn)
        self.materials_cache = pd.read_sql_query("SELECT * FROM materials", self.conn)
        self.work_materials_cache = pd.read_sql_query("SELECT * FROM work_materials", self.conn)
        self.split_prices_cache = pd.read_sql_query("SELECT * FROM split_prices", self.conn)

        # Нормализация id: повреждённые строки без числового первичного ключа
        # (NULL/NaN) нельзя ни показать, ни использовать как ключ — иначе
        # int(row['id']) падает с «cannot convert float NaN to integer».
        self._normalize_id_cache('works')
        self._normalize_id_cache('materials')
        self._normalize_id_cache('split_prices')
        self._normalize_link_keys()

        # Убедимся, что колонка round_up присутствует (для старых БД после ALTER)
        if 'round_up' not in self.work_materials_cache.columns:
            self.work_materials_cache['round_up'] = 0

        # Нормализация флага округления: NULL/NaN/нечисловые значения должны
        # означать «выключено» (0), иначе bool(NaN) в get_work_with_materials
        # даёт True и ошибочно включает округление объёма вверх.
        self.work_materials_cache['round_up'] = (
            pd.to_numeric(self.work_materials_cache['round_up'], errors='coerce')
            .fillna(0)
            .astype(int)
            .ne(0)
            .astype(int)
        )

        # Убедимся, что типы данных корректны
        for col in ['price_1', 'price_2', 'consumption_1', 'consumption_2']:
            if col in self.works_cache.columns:
                self.works_cache[col] = pd.to_numeric(self.works_cache[col], errors='coerce').fillna(0.0)
            if col in self.materials_cache.columns:
                self.materials_cache[col] = pd.to_numeric(self.materials_cache[col], errors='coerce').fillna(0.0)
            if col in self.work_materials_cache.columns:
                self.work_materials_cache[col] = pd.to_numeric(self.work_materials_cache[col], errors='coerce').fillna(0.0)

        if 'price_no_vat' in self.split_prices_cache.columns:
            self.split_prices_cache['price_no_vat'] = pd.to_numeric(
                self.split_prices_cache['price_no_vat'], errors='coerce').fillna(0.0)
        if 'price_vat' in self.split_prices_cache.columns:
            self.split_prices_cache['price_vat'] = pd.to_numeric(
                self.split_prices_cache['price_vat'], errors='coerce').fillna(0.0)

        self.works_dirty = False
        self.materials_dirty = False
        self.work_materials_dirty = False
        self.split_prices_dirty = False
        # Сброс кэшированных индексов — данные полностью перезаписаны
        self._works_index = None
        self._materials_index = None

        # Считываем rev из meta — локальная копия счётчика изменений БД.
        try:
            row = self.conn.execute("SELECT value FROM meta WHERE key='rev'").fetchone()
            self._local_rev = int(row[0]) if row else 0
        except (sqlite3.OperationalError, ValueError):
            self._local_rev = 0

    def _bump_rev(self):
        """Инкрементирует счётчик ревизий БД (meta.rev) и обновляет локальную копию.

        Ошибка обновления счётчика не должна «ронять» уже сохранённые данные:
        она логируется, а локальная копия остаётся прежней (другие экземпляры
        просто не увидят это изменение до следующего обновления).
        """
        def _do():
            """Инкремент meta.rev в одной транзакции (для повтора при блокировке)."""
            try:
                self.conn.execute(
                    "INSERT INTO meta(key, value) VALUES('rev', '1') "
                    "ON CONFLICT(key) DO UPDATE "
                    "SET value = CAST(CAST(value AS INTEGER)+1 AS TEXT)")
                self.conn.commit()
            except sqlite3.OperationalError:
                self.conn.rollback()
                raise

        try:
            self._execute_with_retry(_do)
        except sqlite3.Error:
            logger.exception("Не удалось обновить счётчик ревизий meta.rev")
            return
        rev = self._read_rev()
        if rev > self._local_rev:
            self._local_rev = rev

    def check_external_changes(self) -> bool:
        """Проверяет, менялась ли БД другим экземпляром программы.

        Сравнивает счётчик ревизий в ``meta.rev`` с локальной копией.
        Возвращает ``True``, если ревизия в БД больше — значит другой процесс
        записал изменения.

        Returns:
            bool: True если есть внешние изменения.
        """
        return self._read_rev() > self._local_rev

    def has_local_changes(self) -> bool:
        """Есть ли незаписанные локальные изменения (pending реестр)."""
        return self._has_pending()

    def reload(self):
        """Перезагружает все кэши из БД (для применения внешних изменений).

        Сбрасывает реестр pending и dirty-флаги. После вызова кэши
        полностью соответствуют актуальному состоянию базы данных.
        """
        self._clear_pending()
        self._load_from_sqlite()

    def _read_rev(self) -> int:
        """Возвращает текущее значение meta.rev из БД."""
        try:
            row = self.conn.execute("SELECT value FROM meta WHERE key='rev'").fetchone()
            return int(row[0]) if row else 0
        except (sqlite3.OperationalError, ValueError):
            return 0

    @property
    def rev(self) -> int:
        """Счётчик ревизий БД (текущее значение meta.rev)."""
        return self._local_rev

    def _migrate_from_excel(self):
        """Мигрирует данные из legacy Excel-файла в нормализованную структуру SQLite.
        
        Преобразует плоскую таблицу Excel в три нормализованные таблицы:
        works, materials, work_materials. Создаёт резервную копию исходного Excel.
        
        Args:
            legacy_path: путь к Excel-файлу (используется self.legacy_path).
            
        Returns:
            None: данные сохраняются в кэш и записываются в SQLite.
        """
        logger.info("Миграция с Excel: %s", self.legacy_path)

        try:
            df = pd.read_excel(self.legacy_path)
        except Exception:
            logger.exception("Ошибка чтения Excel при миграции: %s", self.legacy_path)
            self._create_empty_db()
            return

        required_cols = ['Работа', 'Ед_изм_раб']
        if not all(col in df.columns for col in required_cols):
            logger.warning("Неверный формат Excel, создаём пустую БД: %s", self.legacy_path)
            self._create_empty_db()
            return
        # Колонки цен могли отсутствовать (старый 7-колоночный формат) —
        # отсутствующие принимаются как 0 вместо отказа от миграции.
        for col in ('Цена_раб_1', 'Цена_раб_2', 'Расход_1', 'Расход_2',
                    'Цена_мат_1', 'Цена_мат_2', 'Материал', 'Ед_изм'):
            if col not in df.columns:
                logger.warning("Колонка %s отсутствует в legacy-файле — подставится 0/'-'", col)
                df[col] = 0.0 if col.startswith(('Цена', 'Расход')) else '-'

        works_list = []
        materials_list = []
        links_list = []

        work_id = 1
        mat_id = 1
        work_id_map = {}
        mat_id_map = {}

        for _, row in df.iterrows():
            work_name = str(row['Работа']).strip()
            if not work_name:
                continue
            mat_name = str(row.get('Материал', '-')).strip()

            # Работа — добавляем один раз
            if work_name not in work_id_map:
                work_id_map[work_name] = work_id
                works_list.append({
                    'id': work_id,
                    'name': work_name,
                    'unit': str(row.get('Ед_изм_раб', '')).strip(),
                    'price_1': _safe_float(row.get('Цена_раб_1')),
                    'price_2': _safe_float(row.get('Цена_раб_2')),
                })
                work_id += 1

            # Материал + связь
            if mat_name not in ('', '-', '0', 'nan'):
                if mat_name not in mat_id_map:
                    mat_id_map[mat_name] = mat_id
                    materials_list.append({
                        'id': mat_id,
                        'name': mat_name,
                        'unit': str(row.get('Ед_изм', '')).strip(),
                        'price_1': _safe_float(row.get('Цена_мат_1')),
                        'price_2': _safe_float(row.get('Цена_мат_2')),
                    })
                    mat_id += 1

                links_list.append({
                    'work_id': work_id_map[work_name],
                    'material_id': mat_id_map[mat_name],
                    'consumption_1': _safe_float(row.get('Расход_1')),
                    'consumption_2': _safe_float(row.get('Расход_2')),
                    'round_up': 0,
                })

        # Создаём DataFrame из собранных данных
        self.works_cache = pd.DataFrame(works_list, columns=WORKS_COLS) if works_list else pd.DataFrame(columns=WORKS_COLS)
        self.materials_cache = pd.DataFrame(materials_list, columns=MATERIALS_COLS) if materials_list else pd.DataFrame(columns=MATERIALS_COLS)
        self.work_materials_cache = pd.DataFrame(links_list, columns=WORK_MATERIALS_COLS) if links_list else pd.DataFrame(columns=WORK_MATERIALS_COLS)
        self.split_prices_cache = pd.DataFrame(columns=SPLIT_PRICES_COLS)

        # Сохраняем в SQLite
        self._save_to_sqlite(force=True)

        # Резервная копия исходного Excel
        backup_path = self.legacy_path.rsplit('.', 1)[0] + '_backup.xlsx'
        if not os.path.exists(backup_path):
            try:
                df.to_excel(backup_path, index=False)
                logger.info("Миграция завершена. Резервная копия: %s", backup_path)
            except Exception:
                logger.exception("Не удалось создать резервную копию Excel")

    def _create_empty_db(self):
        """Создаёт пустую нормализованную базу данных.
        
        Инициализирует таблицы и создаёт пустые DataFrame для всех кэшей.
        """
        self._create_tables()
        self.works_cache = pd.DataFrame(columns=WORKS_COLS)
        self.materials_cache = pd.DataFrame(columns=MATERIALS_COLS)
        self.work_materials_cache = pd.DataFrame(columns=WORK_MATERIALS_COLS)
        self.split_prices_cache = pd.DataFrame(columns=SPLIT_PRICES_COLS)
        self._works_index = None
        self._materials_index = None
        self._save_to_sqlite(force=True)

    def _backup_database(self):
        """Создаёт резервную копию SQLite-базы с меткой времени и ротацией.

        Использует SQLite Backup API (корректно работает с открытым соединением
        и режимом WAL). В имя копии включается имя пользователя, чтобы в общей
        папке каждый экземпляр ротировал только СВОИ копии и не удалял чужие.
        Хранится не более ``BACKUP_KEEP`` последних копий пользователя.
        """
        if not os.path.exists(self.sqlite_path):
            return
        try:
            ts = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
            bak_path = f"{self._backup_prefix()}{ts}.bak"
            dst = sqlite3.connect(bak_path)
            try:
                self.conn.backup(dst)
            finally:
                dst.close()
            self._prune_backups()
            self._dirty_since_backup = False
        except Exception:
            logger.exception("Не удалось создать резервную копию БД")

    def _backup_prefix(self) -> str:
        """Префикс имён резервных копий текущего пользователя."""
        try:
            import getpass
            user = getpass.getuser()
        except Exception:
            user = os.environ.get("USERNAME") or os.environ.get("USER") or "default"
        user = "".join(ch if ch.isalnum() or ch in "-_" else "_" for ch in user)
        return f"{self.sqlite_path}.{user}."

    def _prune_backups(self):
        """Удаляет старые резервные копии ТЕКУЩЕГО пользователя.

        В общих папках лежат копии разных пользователей. Ротация ограничена
        собственным префиксом (``<db>.<user>.*.bak``), поэтому чужие копии и
        legacy-копии без имени пользователя не удаляются.
        """
        import glob
        try:
            backups = sorted(glob.glob(self._backup_prefix() + "*.bak"))
            for old in backups[:-BACKUP_KEEP]:
                try:
                    os.remove(old)
                except OSError:
                    logger.warning("Не удалось удалить старый бэкап: %s", old)
        except Exception:
            logger.exception("Ошибка очистки старых резервных копий")

    @staticmethod
    def _append_row(df: pd.DataFrame, values: list) -> pd.DataFrame:
        """Добавляет строку в конец DataFrame, гарантируя уникальную метку индекса.

        После удалений (``df[df['id'] != x]``) метки индекса DataFrame имеют
        пропуски. В этом случае ``df.loc[len(df)]`` попал бы в существующую
        метку и ПЕРЕЗАПИСАЛ чужую строку вместо добавления новой. Поэтому при
        обнаружении пропусков индекс нормализуется (RangeIndex).

        Args:
            df (pd.DataFrame): таблица-кэш.
            values (list): значения новой строки в порядке колонок.

        Returns:
            pd.DataFrame: таблица с добавленной строкой.
        """
        if len(df) and df.index[-1] != len(df) - 1:
            df = df.reset_index(drop=True)
        df.loc[len(df)] = values
        return df

    def _has_pending(self) -> bool:
        """Возвращает True, если есть незаписанные операции в реестре."""
        return any(p['insert'] or p['update'] or p['delete']
                   for p in self._pending.values())

    def _clear_pending(self):
        """Очищает реестр ожидающих операций после успешной записи."""
        for p in self._pending.values():
            p['insert'].clear()
            p['update'].clear()
            p['delete'].clear()

    def _register_insert(self, table: str, key, row: dict):
        """Регистрирует вставку строки в реестре ожидающих операций."""
        p = self._pending[table]
        p['delete'].discard(key)
        p['insert'][key] = row

    def _register_update(self, table: str, key, row: dict):
        """Регистрирует обновление строки (или вставку, если она ещё не записана)."""
        p = self._pending[table]
        if key in p['insert']:
            p['insert'][key] = row
        else:
            p['update'][key] = row

    def _register_delete(self, table: str, key):
        """Регистрирует удаление строки по ключу."""
        p = self._pending[table]
        p['insert'].pop(key, None)
        p['update'].pop(key, None)
        p['delete'].add(key)

    def _drop_pending_links_for_work(self, work_id: int):
        """Убирает из реестра связи, относящиеся к указанной работе."""
        p = self._pending['work_materials']
        for store in (p['insert'], p['update']):
            for k in [k for k in store if k[0] == work_id]:
                del store[k]
        p['delete'] = {k for k in p['delete'] if k[0] != work_id}

    def _cache_row_dict(self, cache: Optional[pd.DataFrame], key, key_col):
        """Возвращает строку кэша как dict по значению ключевой колонки."""
        if cache is None or cache.empty:
            return None
        m = cache[cache[key_col] == key]
        if m.empty:
            return None
        row = m.iloc[0]
        return {c: row[c] for c in cache.columns}

    def _insert_row_get_id(self, table: str, row: dict) -> int:
        """Немедленно вставляет строку без id и возвращает сгенерированный SQLite id.

        Используется вместо ручного ``cache['id'].max() + 1``: id генерирует
        сама SQLite (lastrowid), поэтому параллельная вставка из другого
        процесса не приводит к конфликту первичного ключа.
        """
        cols = list(row.keys())
        placeholders = ",".join("?" * len(cols))
        sql = f"INSERT INTO {table} ({','.join(cols)}) VALUES ({placeholders})"
        cur = self.conn.execute(sql, [_sql_value(row[c]) for c in cols])
        return int(cur.lastrowid)

    def _execute_with_retry(self, func, *args, **kwargs):
        """Выполняет операцию записи с повтором при блокировке БД.

        В многопользовательском режиме (несколько экземпляров программы на
        одном файле БД) запись может временно упасть с ``sqlite3.OperationalError``
        «database is locked», пока другой процесс держит блокировку. ``busy_timeout``
        покрывает большинство случаев, но для гарантии операция повторяется
        несколько раз с нарастающей задержкой.

        Args:
            func (callable): операция записи (функция без аргументов или с ними).
            *args: позиционные аргументы ``func``.
            **kwargs: именованные аргументы ``func``.

        Returns:
            Результат ``func``.

        Raises:
            sqlite3.OperationalError: если запись не удалась после всех попыток
                или ошибка не связана с блокировкой.
        """
        last_exc = None
        for attempt in range(WRITE_MAX_RETRIES):
            try:
                return func(*args, **kwargs)
            except sqlite3.OperationalError as exc:
                msg = str(exc).lower()
                if "locked" not in msg and "busy" not in msg:
                    raise
                last_exc = exc
                delay = WRITE_RETRY_DELAY * (attempt + 1)
                logger.warning(
                    "БД заблокирована (попытка %d/%d), повтор через %.2f с: %s",
                    attempt + 1, WRITE_MAX_RETRIES, delay, exc)
                time.sleep(delay)
        logger.error("Запись в БД не удалась после %d попыток: %s",
                     WRITE_MAX_RETRIES, last_exc)
        raise last_exc

    def _save_to_sqlite(self, force: bool = False):
        """Сохраняет изменения в SQLite, применяя реестр ожидающих операций.

        В обычном режиме пишется только зарегистрированная дельта (изменённые
        строки), а не вся таблица — это исключает затирание правок других
        пользователей при многопользовательской работе с одним файлом БД.
        При ``force=True`` (создание/миграция базы) выполняется полная запись
        кэшей.

        Запись оборачивается в ``BEGIN IMMEDIATE``, чтобы захватить блокировку
        записи заранее и не получить ``SQLITE_BUSY`` на середине транзакции.
        ``PRAGMA foreign_keys`` меняется вне транзакции (SQLite игнорирует его
        внутри активной транзакции).

        Args:
            force (bool): записать все таблицы независимо от реестра
                (используется при создании и миграции базы).
        """
        os.makedirs(self.db_folder, exist_ok=True)

        # Бэкап — только при force (создание/миграция) или при явном flush()
        # на выходе. Одиночное удаление/добавление не должно плодить .bak.
        if force:
            self._backup_database()

        self._create_tables()

        # Запоминаем были ли установлены dirty-флаги (для _dirty_since_backup).
        had_dirty = (self.works_dirty or self.materials_dirty
                     or self.work_materials_dirty or self.split_prices_dirty)
        has_pending = self._has_pending()
        has_work = force or has_pending

        # Фиксируем все незафиксированные изменения (в т.ч. немедленные вставки
        # из add_work/add_material/add_split_price через lastrowid).
        self.conn.commit()

        if not has_work:
            # Нет pending и не force — коммит выше зафиксировал немедленные
            # вставки. Отмечаем запись и сбрасываем флаги.
            if had_dirty:
                self._dirty_since_backup = True
                self._bump_rev()
            self._clear_pending()
            self.works_dirty = False
            self.materials_dirty = False
            self.work_materials_dirty = False
            self.split_prices_dirty = False
            return

        # BEGIN IMMEDIATE — вне транзакции (после commit).
        if force:
            self.conn.execute("PRAGMA foreign_keys=OFF")

        def _write():
            """Тело транзакции: полная запись (force) либо дельта pending-операций."""
            if force:
                self._write_all_tables()
            else:
                self._apply_pending()

        try:
            self.conn.execute("BEGIN IMMEDIATE")
            try:
                self._execute_with_retry(_write)
                self.conn.commit()
            except Exception:
                self.conn.rollback()
                raise
        finally:
            if force:
                self.conn.execute("PRAGMA foreign_keys=ON")

        # Была реальная запись — отмечаем для flush().
        self._dirty_since_backup = True
        self._bump_rev()

        self._clear_pending()
        self.works_dirty = False
        self.materials_dirty = False
        self.work_materials_dirty = False
        self.split_prices_dirty = False

    def _apply_pending(self):
        """Применяет реестр ожидающих операций к SQLite (дельта-запись).

        Для каждой таблицы сначала выполняются DELETE, затем UPDATE, затем
        INSERT (``INSERT ... ON CONFLICT DO UPDATE`` — upsert, безопасный при
        повторной записи той же строки).
        """
        # Сначала удаления — чтобы вставка с тем же id (переиспользование) не
        # конфликтовала, и чтобы каскад FK сработал корректно.
        for table, key_cols in (
                ('works', ('id',)), ('materials', ('id',)),
                ('split_prices', ('id',)),
                ('work_materials', ('work_id', 'material_id'))):
            deletes = self._pending[table]['delete']
            if not deletes:
                continue
            where = " AND ".join(f"{c}=?" for c in key_cols)
            if len(key_cols) == 1:
                self.conn.executemany(
                    f"DELETE FROM {table} WHERE {where}",
                    [(k,) for k in deletes])
            else:
                self.conn.executemany(
                    f"DELETE FROM {table} WHERE {where}", list(deletes))

        # Обновления существующих строк.
        for table, key_cols in (
                ('works', ('id',)), ('materials', ('id',)),
                ('split_prices', ('id',)),
                ('work_materials', ('work_id', 'material_id'))):
            updates = self._pending[table]['update']
            if not updates:
                continue
            for key, row in updates.items():
                set_cols = [c for c in row.keys() if c not in key_cols]
                if not set_cols:
                    continue
                set_clause = ",".join(f"{c}=?" for c in set_cols)
                vals = [_sql_value(row[c]) for c in set_cols]
                key_vals = [_sql_value(key)] if len(key_cols) == 1 else [_sql_value(k) for k in key]
                self.conn.execute(
                    f"UPDATE {table} SET {set_clause} WHERE " +
                    " AND ".join(f"{c}=?" for c in key_cols),
                    vals + key_vals)

        # Вставки (upsert). Для works/materials/split_prices id генерируется
        # заранее через lastrowid, поэтому вставка обычно приходит с id;
        # ON CONFLICT защищает от повторной записи той же строки.
        for table, key_cols in (
                ('works', ('id',)), ('materials', ('id',)),
                ('split_prices', ('id',)),
                ('work_materials', ('work_id', 'material_id'))):
            inserts = self._pending[table]['insert']
            if not inserts:
                continue
            for key, row in inserts.items():
                cols = list(row.keys())
                placeholders = ",".join("?" * len(cols))
                col_list = ",".join(cols)
                upd_cols = [c for c in cols if c not in key_cols]
                conflict = ",".join(key_cols)
                if upd_cols:
                    do_update = (" DO UPDATE SET " +
                                 ",".join(f"{c}=excluded.{c}" for c in upd_cols))
                else:
                    do_update = " DO NOTHING"
                self.conn.execute(
                    f"INSERT INTO {table} ({col_list}) VALUES ({placeholders})"
                    f" ON CONFLICT({conflict}){do_update}",
                    [_sql_value(row[c]) for c in cols])

    def _write_all_tables(self):
        """Полностью перезаписывает таблицы из кэшей (для force-режима).

        Используется только при создании пустой базы и миграции из Excel,
        когда реестр pending не заполнялся.
        """
        # Порядок удаления учитывает FK, даже если они временно выключены.
        self.conn.execute("DELETE FROM work_materials")
        self.conn.execute("DELETE FROM works")
        self.conn.execute("DELETE FROM materials")
        self.conn.execute("DELETE FROM split_prices")
        for cache, table in (
                (self.works_cache, 'works'),
                (self.materials_cache, 'materials'),
                (self.work_materials_cache, 'work_materials'),
                (self.split_prices_cache, 'split_prices')):
            if cache is None or cache.empty:
                continue
            col_list = ",".join(cache.columns)
            placeholders = ",".join("?" * len(cache.columns))
            self.conn.executemany(
                f"INSERT INTO {table} ({col_list}) VALUES ({placeholders})",
                [tuple(_sql_value(v) for v in r)
                 for r in cache.itertuples(index=False, name=None)])

    def _persist(self):
        """Немедленно записывает изменённые кэши в SQLite (сквозная запись).

        Вызывается из каждого метода-мутатора, чтобы изменение не оставалось
        только в памяти: раньше оно пропадало при аварийном завершении,
        потому что запись случалась лишь в ``flush()`` (переключение базы,
        выход из программы).

        Внутри ``batch()`` запись откладывается до выхода из блока — так
        пакетные операции (импорт из Excel, перенос из сплит-формы) делают
        одну запись вместо тысяч.
        """
        if self._batch_depth > 0:
            return
        self._save_to_sqlite()

    @contextmanager
    def batch(self):
        """Откладывает запись на диск до выхода из блока (для пакетных операций).

        Example:
            with db_mgr.batch():
                for row in many_rows:
                    db_mgr.add_work(...)   # одна запись на весь цикл
        """
        self._batch_depth += 1
        try:
            yield
        finally:
            self._batch_depth -= 1
            if self._batch_depth == 0:
                self._save_to_sqlite()
    
    def flush(self):
        """Принудительно сохраняет все изменения на диск.

        Создаёт резервную копию, только если данные менялись после
        предыдущего бэкапа (_dirty_since_backup). Повторные вызовы без
        изменений не плодят лишние .bak-файлы — это устраняет проблему
        «бэкап на каждый выход/переключение базы».
        """
        if (self.works_dirty or self.materials_dirty
                or self.work_materials_dirty or self.split_prices_dirty):
            self._save_to_sqlite()
        # Бэкап — один раз на изменение данных, а не на каждый вызов flush().
        if self._dirty_since_backup:
            self._backup_database()

    # -------------------------------------------------------------------------
    # Методы для работы с работами
    # -------------------------------------------------------------------------

    def get_works(self) -> pd.DataFrame:
        """Возвращает копию кэша работ.
        
        Returns:
            pd.DataFrame: копия таблицы работ.
        """
        return self.works_cache.copy()

    @staticmethod
    def _norm_name(name) -> str:
        """Нормализует имя для поиска/сравнения: trim + регистронезависимо."""
        return str(name).strip().casefold()

    def get_work_by_name(self, name: str) -> Optional[pd.Series]:
        """Находит работу в кэше по совпадению имени (без учёта регистра).

        Использует индекс «имя → позиция», который строится один раз и
        сбрасывается при изменении кэша работ. Это избавляет от полного
        скана DataFrame на каждый вызов (``build_work_block`` вызывает метод
        для каждой работы при пересборке сметы).

        Args:
            name (str): название работы для поиска.

        Returns:
            pd.Series или None: строка работы, если найдена, иначе None.
        """
        if self._works_index is None:
            self._works_index = self._build_name_index(self.works_cache)
        pos = self._works_index.get(self._norm_name(name))
        return self.works_cache.iloc[pos] if pos is not None else None

    @staticmethod
    def _build_name_index(df: pd.DataFrame) -> dict:
        """Строит словарь «нормализованное имя → позиция (iloc)».

        Ключ — ``str(name).strip().casefold()``: «Кровля» и «кровля »
        считаются одной работой. При дубликатах имён сохраняется первая
        позиция — это повторяет прежнее поведение ``result.iloc[0]``.

        Args:
            df (pd.DataFrame): таблица с колонкой 'name'.

        Returns:
            dict: отображение нормализованного имени на позицию строки.
        """
        if df is None or df.empty:
            return {}
        names = df['name'].astype(str).tolist()
        index = {}
        for pos, n in enumerate(names):
            key = DatabaseManager._norm_name(n)
            if key not in index:
                index[key] = pos
        return index

    def add_work(self, name: str, unit: str, price_1: float, price_2: float) -> int:
        """Добавляет новую работу, генерируя id средствами SQLite (lastrowid).

        Строка вставляется в SQLite немедленно без явного id, поэтому id
        назначает сама БД — это исключает конфликт первичного ключа при
        параллельной вставке из другого процесса.

        Args:
            name (str): название работы.
            unit (str): единица измерения.
            price_1 (float): цена варианта 1.
            price_2 (float): цена варианта 2.

        Returns:
            int: id созданной работы (или существующей с тем же именем).
        """
        existing = self.get_work_by_name(name)
        if existing is not None:
            logger.warning("Работа «%s» уже существует (id=%s) — повторно не добавляется",
                           name, existing['id'])
            return int(existing['id'])
        row = {'name': name, 'unit': unit, 'price_1': price_1, 'price_2': price_2}
        new_id = self._execute_with_retry(self._insert_row_get_id, 'works', row)
        self.works_cache = self._append_row(
            self.works_cache, [new_id, name, unit, price_1, price_2])
        self.works_dirty = True
        self._works_index = None
        self._persist()
        return new_id

    def update_work(self, work_id: int, **kwargs):
        """Обновляет поля работы по её id.

        Args:
            work_id (int): id работы для обновления.
            **kwargs: словари с полями для обновления (key, value).
        """
        mask = self.works_cache['id'] == work_id
        for key, value in kwargs.items():
            if key in WORKS_COLS:
                self.works_cache.loc[mask, key] = value
        row = self._cache_row_dict(self.works_cache, work_id, 'id')
        if row is not None:
            self._register_update('works', int(work_id), row)
        self.works_dirty = True
        self._works_index = None
        self._persist()

    def delete_work(self, work_id: int):
        """Удаляет работу и все её связи из кэша.

        Удаление связей в SQLite выполняется каскадом FK (``ON DELETE CASCADE``),
        поэтому в реестре регистрируется только удаление самой работы.

        Args:
            work_id (int): id работы для удаления.
        """
        self.works_cache = self.works_cache[self.works_cache['id'] != work_id]
        self.work_materials_cache = self.work_materials_cache[
            self.work_materials_cache['work_id'] != work_id]
        self._register_delete('works', int(work_id))
        self._drop_pending_links_for_work(int(work_id))
        self.works_dirty = True
        self.work_materials_dirty = True
        self._works_index = None
        self._persist()

    # -------------------------------------------------------------------------
    # Методы для работы с материалами
    # -------------------------------------------------------------------------

    def get_materials(self) -> pd.DataFrame:
        """Возвращает копию кэша материалов.
        
        Returns:
            pd.DataFrame: копия таблицы материалов.
        """
        return self.materials_cache.copy()

    def get_material_by_name(self, name: str) -> Optional[pd.Series]:
        """Находит материал в кэше по точному совпадению имени.

        Использует индекс «имя → позиция» (см. ``get_work_by_name``),
        чтобы не сканировать весь DataFrame на каждый вызов.

        Args:
            name (str): название материала для поиска.
            
        Returns:
            pd.Series или None: строка материала, если найдена, иначе None.
        """
        if self._materials_index is None:
            self._materials_index = self._build_name_index(self.materials_cache)
        pos = self._materials_index.get(self._norm_name(name))
        return self.materials_cache.iloc[pos] if pos is not None else None

    def add_material(self, name: str, unit: str, price_1: float, price_2: float) -> int:
        """Добавляет новый материал, генерируя id средствами SQLite (lastrowid).

        Строка вставляется в SQLite немедленно без явного id, поэтому id
        назначает сама БД — это исключает конфликт первичного ключа при
        параллельной вставке из другого процесса.

        Args:
            name (str): название материала.
            unit (str): единица измерения.
            price_1 (float): цена варианта 1.
            price_2 (float): цена варианта 2.

        Returns:
            int: id созданного материала (или существующего с тем же именем).
        """
        existing = self.get_material_by_name(name)
        if existing is not None:
            logger.warning("Материал «%s» уже существует (id=%s) — повторно не добавляется",
                           name, existing['id'])
            return int(existing['id'])
        row = {'name': name, 'unit': unit, 'price_1': price_1, 'price_2': price_2}
        new_id = self._execute_with_retry(self._insert_row_get_id, 'materials', row)
        self.materials_cache = self._append_row(
            self.materials_cache, [new_id, name, unit, price_1, price_2])
        self.materials_dirty = True
        self._materials_index = None
        self._persist()
        return new_id

    def update_material(self, material_id: int, **kwargs):
        """Обновляет поля материала по его id.

        Args:
            material_id (int): id материала для обновления.
            **kwargs: словари с полями для обновления (key, value).
        """
        mask = self.materials_cache['id'] == material_id
        for key, value in kwargs.items():
            if key in MATERIALS_COLS:
                self.materials_cache.loc[mask, key] = value
        row = self._cache_row_dict(self.materials_cache, material_id, 'id')
        if row is not None:
            self._register_update('materials', int(material_id), row)
        self.materials_dirty = True
        self._materials_index = None
        self._persist()

    def delete_material(self, material_id: int):
        """Удаляет материал и все его связи из кэша.

        Удаление связей в SQLite выполняется каскадом FK (``ON DELETE CASCADE``),
        поэтому в реестре регистрируется только удаление самого материала.

        Args:
            material_id (int): id материала для удаления.
        """
        self.materials_cache = self.materials_cache[
            self.materials_cache['id'] != material_id]
        self.work_materials_cache = self.work_materials_cache[
            self.work_materials_cache['material_id'] != material_id]
        self._register_delete('materials', int(material_id))
        # Убираем из реестра связи этого материала (каскад удалит их в БД).
        p = self._pending['work_materials']
        for store in (p['insert'], p['update']):
            for k in [k for k in store if k[1] == material_id]:
                del store[k]
        p['delete'] = {k for k in p['delete'] if k[1] != material_id}
        self.materials_dirty = True
        self.work_materials_dirty = True
        self._materials_index = None
        self._persist()

    def upsert_materials_bulk(self, items: list) -> tuple:
        """Пакетно добавляет или обновляет материалы (без зависания на больших объёмах).

        Новые материалы вставляются с id, сгенерированным SQLite (lastrowid),
        поэтому параллельные вставки из другого процесса не конфликтуют.
        Изменённые материалы регистрируются в реестре для дельта-записи.

        Args:
            items (list[dict]): список записей с ключами name, unit, price_1, price_2.

        Returns:
            tuple(int, int): (количество добавленных, количество обновлённых).
        """
        if not items:
            return 0, 0

        if self.materials_cache is None:
            self.materials_cache = pd.DataFrame(columns=MATERIALS_COLS)

        df = self.materials_cache
        existing = {}
        if not df.empty:
            ids = df['id'].tolist()
            names = df['name'].astype(str).tolist()
            for pos, n in enumerate(names):
                key = self._norm_name(n)
                if key not in existing:
                    existing[key] = int(ids[pos])

        added = 0
        updated = 0

        for it in items:
            name = str(it.get('name', '')).strip()
            if not name:
                continue
            unit = str(it.get('unit', '')).strip()
            p1 = float(it.get('price_1', 0.0) or 0.0)
            p2 = float(it.get('price_2', 0.0) or 0.0)
            key = self._norm_name(name)
            if key in existing:
                mid = existing[key]
                mask = df['id'] == mid
                # name тоже обновляем: поиск идёт по нормализованному имени
                # (_norm_name), а в реестр записи уходит новое имя — иначе
                # кэш расходился бы с БД после переименования.
                df.loc[mask, 'name'] = name
                df.loc[mask, 'unit'] = unit
                df.loc[mask, 'price_1'] = p1
                df.loc[mask, 'price_2'] = p2
                self._register_update('materials', int(mid), {
                    'id': int(mid), 'name': name, 'unit': unit,
                    'price_1': p1, 'price_2': p2,
                })
                updated += 1
            else:
                row = {'name': name, 'unit': unit, 'price_1': p1, 'price_2': p2}
                new_id = self._execute_with_retry(
                    self._insert_row_get_id, 'materials', row)
                df = self._append_row(df, [new_id, name, unit, p1, p2])
                self.materials_cache = df
                existing[key] = new_id
                added += 1

        self.materials_dirty = True
        self._materials_index = None
        self._persist()
        return added, updated

    # -------------------------------------------------------------------------
    # Методы для работы со связями
    # -------------------------------------------------------------------------

    def get_work_with_materials(self, work_name: str) -> Optional[Dict]:
        """Возвращает работу со всеми привязанными материалами (JOIN).

        Args:
            work_name (str): название работы для поиска.

        Returns:
            dict или None: словарь с ключами 'work' (pd.Series) и
                'materials' (list[dict]), или None если работа не найдена.
                Каждый материал содержит 'material_id' — id записи в
                справочнике: UI работает по id, а не по названию, которое
                может измениться уже после заполнения таблицы связей.
        """
        work = self.get_work_by_name(work_name)
        if work is None:
            return None
        work_id = work['id']
        mask = self.work_materials_cache['work_id'] == work_id
        links = self.work_materials_cache[mask]
        materials = []
        for _, link in links.iterrows():
            matched = self.materials_cache[self.materials_cache['id'] == link['material_id']]
            if matched.empty:
                # Висячая связь (материал удалён или повреждён) — пропускаем,
                # иначе .iloc[0] роняет весь JOIN с IndexError.
                logger.warning("Связь ссылается на отсутствующий материал id=%s",
                               link['material_id'])
                continue
            mat = matched.iloc[0]
            round_up_val = link.get('round_up', 0)
            if pd.isna(round_up_val):
                round_up_val = 0
            materials.append({
                'material_id': int(mat['id']),
                'name': mat['name'], 'unit': mat['unit'],
                'price_1': mat['price_1'], 'price_2': mat['price_2'],
                'consumption_1': link['consumption_1'], 'consumption_2': link['consumption_2'],
                'round_up': bool(round_up_val)
            })
        return {'work': work, 'materials': materials}

    def add_work_material_link(self, work_id: int, material_id: int,
                               consumption_1: float, consumption_2: float,
                               round_up: Optional[bool] = None):
        """Добавляет или обновляет связь между работой и материалом.

        Если связь уже существует — обновляет нормы расхода. Иначе создаёт
        новую (регистрируется как вставка в реестр pending).

        Args:
            work_id (int): id работы.
            material_id (int): id материала.
            consumption_1 (float): норма расхода варианта 1.
            consumption_2 (float): норма расхода варианта 2.
            round_up (bool | None): округлять объём вверх до целого.
                None (по умолчанию) — сохранить текущий флаг существующей
                связи, для новой связи принять False. Так legacy-импорт
                (save_legacy_dataframe) и повторное добавление связи не
                сбрасывают настройку пользователя; явное True/False
                применяется всегда.
        """
        wid, mid = int(work_id), int(material_id)
        mask = (self.work_materials_cache['work_id'] == wid) & (
            self.work_materials_cache['material_id'] == mid)
        exists = bool(mask.any())
        if round_up is None:
            if exists:
                cur = self.work_materials_cache.loc[mask, 'round_up'].iloc[0]
                round_up = bool(cur) if pd.notna(cur) else False
            else:
                round_up = False
        flag = int(bool(round_up))
        row = {
            'work_id': wid, 'material_id': mid,
            'consumption_1': consumption_1, 'consumption_2': consumption_2,
            'round_up': flag,
        }
        if exists:
            self.work_materials_cache.loc[mask, 'consumption_1'] = consumption_1
            self.work_materials_cache.loc[mask, 'consumption_2'] = consumption_2
            self.work_materials_cache.loc[mask, 'round_up'] = flag
            self._register_update('work_materials', (wid, mid), row)
        else:
            self.work_materials_cache = self._append_row(
                self.work_materials_cache, [wid, mid, consumption_1, consumption_2, flag])
            self._register_insert('work_materials', (wid, mid), row)
        self.work_materials_dirty = True
        self._persist()

    def has_work_material_link(self, work_id: int, material_id: int) -> bool:
        """Проверяет, существует ли связь между работой и материалом.

        Args:
            work_id (int): id работы.
            material_id (int): id материала.

        Returns:
            bool: True, если связь уже есть в кэше.
        """
        if self.work_materials_cache is None or self.work_materials_cache.empty:
            return False
        mask = (self.work_materials_cache['work_id'] == work_id) & (self.work_materials_cache['material_id'] == material_id)
        return bool(mask.any())

    def remove_work_material_link(self, work_id: int, material_id: int):
        """Удаляет связь между конкретной работой и материалом.

        Args:
            work_id (int): id работы.
            material_id (int): id материала.
        """
        mask = (self.work_materials_cache['work_id'] == work_id) & (self.work_materials_cache['material_id'] == material_id)
        self.work_materials_cache = self.work_materials_cache[~mask]
        self._register_delete('work_materials', (int(work_id), int(material_id)))
        self.work_materials_dirty = True
        self._persist()

    def delete_work_material_links_by_work(self, work_id: int):
        """Удаляет ВСЕ связи материалов для указанной работы.

        Используется при редактировании работы — сначала удаляются старые
        связи, затем создаются новые.

        Args:
            work_id (int): id работы, связи которой нужно удалить.
        """
        links = self.work_materials_cache[self.work_materials_cache['work_id'] == work_id]
        keys = [(int(r['work_id']), int(r['material_id'])) for _, r in links.iterrows()]
        self.work_materials_cache = self.work_materials_cache[self.work_materials_cache['work_id'] != work_id]
        for k in keys:
            self._register_delete('work_materials', k)
        self.work_materials_dirty = True
        self._persist()

    # -------------------------------------------------------------------------
    # Справочник цен из сплит-формы
    # -------------------------------------------------------------------------

    def get_split_prices(self) -> pd.DataFrame:
        """Возвращает копию кэша справочника цен из сплит-формы.

        Returns:
            pd.DataFrame: копия таблицы split_prices.
        """
        if self.split_prices_cache is None:
            return pd.DataFrame(columns=SPLIT_PRICES_COLS)
        return self.split_prices_cache.copy()

    def count_split_prices(self) -> int:
        """Возвращает количество записей в справочнике цен.

        Returns:
            int: число позиций (0, если справочник пуст).
        """
        if self.split_prices_cache is None:
            return 0
        return int(len(self.split_prices_cache))

    def set_split_prices(self, records: list) -> int:
        """Полностью заменяет справочник цен записями из сплит-формы.

        Используется редко (основной путь — инкрементальное обновление).
        Регистрация идёт через реестр pending: сначала удаляются все текущие
        позиции, затем вставляются новые с id, сгенерированным SQLite.

        Args:
            records (list[dict]): список записей с ключами code, name, unit,
                price_no_vat, price_vat, kind, group_code, group_name.

        Returns:
            int: количество записей, загруженных в справочник.
        """
        if self.split_prices_cache is not None and not self.split_prices_cache.empty:
            for rid in self.split_prices_cache['id'].astype(int).tolist():
                self._register_delete('split_prices', int(rid))

        if records:
            df = pd.DataFrame(records)
            for col in SPLIT_PRICES_COLS:
                if col not in df.columns:
                    df[col] = 0.0 if col in ('price_no_vat', 'price_vat') else ''
            df = df[[c for c in SPLIT_PRICES_COLS if c != 'id']].copy()
            real_ids = [self._execute_with_retry(
                self._insert_row_get_id, 'split_prices', rec)
                for rec in df.to_dict('records')]
            df.insert(0, 'id', real_ids)
            self.split_prices_cache = df[SPLIT_PRICES_COLS].copy()
        else:
            self.split_prices_cache = pd.DataFrame(columns=SPLIT_PRICES_COLS)
        self.split_prices_dirty = True
        return len(self.split_prices_cache)

    def update_split_prices_incremental(self, records: list) -> Dict:
        """Инкрементально обновляет справочник цен из сплит-формы.

        Сравнивает записи по уникальному полю ``code``: добавляет новые
        позиции (id генерирует SQLite), обновляет изменённые (сохраняя id) и
        удаляет отсутствующие в файле. Изменения регистрируются в реестре
        pending и пишутся на диск дельтой (см. ``save_split_prices_now``),
        а не полной перезаписью таблицы.

        Args:
            records (list[dict]): новые записи из сплит-формы с ключами
                code, name, unit, price_no_vat, price_vat, kind,
                group_code, group_name.

        Returns:
            dict: статистика обновлений ``{added, updated, removed}``.
        """
        if self.split_prices_cache is None:
            self.split_prices_cache = pd.DataFrame(columns=SPLIT_PRICES_COLS)

        # Пустой список (битый или пустой файл сплит-формы) не должен стирать
        # справочник: очистка выполняется явно через clear_split_prices().
        if not records:
            logger.warning(
                "update_split_prices_incremental: пустой список записей — "
                "справочник цен оставлен без изменений")
            return {'added': 0, 'updated': 0, 'removed': 0}

        # --- Нормализуем существующий кэш ---
        existing = self.split_prices_cache.copy()
        if existing.empty:
            existing = pd.DataFrame(columns=SPLIT_PRICES_COLS)
        existing['code'] = existing['code'].astype(str).str.strip()

        # --- Нормализуем входящие записи ---
        inc = pd.DataFrame(records or [])
        for col, default in (('code', ''), ('name', ''), ('unit', ''),
                             ('price_no_vat', 0.0), ('price_vat', 0.0),
                             ('kind', ''), ('group_code', ''), ('group_name', '')):
            if col not in inc.columns:
                inc[col] = default
        inc['code'] = inc['code'].astype(str).str.strip()
        inc = inc[inc['code'] != ''].drop_duplicates('code', keep='first')
        inc['price_no_vat'] = pd.to_numeric(inc['price_no_vat'], errors='coerce').fillna(0.0)
        inc['price_vat'] = pd.to_numeric(inc['price_vat'], errors='coerce').fillna(0.0)
        for col in ('name', 'unit', 'kind', 'group_code', 'group_name'):
            inc[col] = inc[col].fillna('').astype(str)

        incoming_codes = set(inc['code'])

        # --- Определяем удалённые коды (есть в кэше, нет во входящих) ---
        if existing.empty:
            removed_ids = []
            removed_count = 0
            kept = existing.copy()
        else:
            mask_remove = ~existing['code'].isin(incoming_codes)
            removed_ids = existing.loc[mask_remove, 'id'].astype(int).tolist()
            removed_count = len(removed_ids)
            kept = existing[~mask_remove].copy()
        # Дубликаты кода: в БД остаётся одна запись, лишние удаляются.
        dedup = kept.drop_duplicates('code', keep='first')
        if len(dedup) != len(kept):
            lost = set(kept['id'].astype(int)) - set(dedup['id'].astype(int))
            removed_ids.extend(int(x) for x in lost)
            removed_count += len(lost)
        kept = dedup

        # Регистрируем удаления в реестре (дельта-запись вместо DELETE ALL).
        for rid in removed_ids:
            self._register_delete('split_prices', int(rid))

        # --- Обновляем совпавшие (сохраняя id) и добавляем новые ---
        update_cols = ('name', 'unit', 'price_no_vat', 'price_vat',
                       'kind', 'group_code', 'group_name')
        if not kept.empty:
            kept_idx = kept.set_index('code')
            inc_idx = inc.set_index('code')
            common = kept_idx.index.intersection(inc_idx.index)
            for col in update_cols:
                kept_idx.loc[common, col] = inc_idx.loc[common, col]
            updated_count = int(len(common))
            # Регистрируем обновления по id (id существующих не меняется).
            for code in common:
                row_id = int(kept_idx.at[code, 'id'])
                self._register_update('split_prices', row_id, {
                    'id': row_id, 'code': code,
                    **{c: kept_idx.at[code, c] for c in update_cols},
                })
            new_codes = inc_idx.index.difference(kept_idx.index)
            new_rows = inc_idx.loc[new_codes].reset_index()
            kept = kept_idx.reset_index()
        else:
            updated_count = 0
            new_rows = inc.reset_index(drop=True)

        added_count = int(len(new_rows))

        # Новые позиции вставляем немедленно (id генерирует SQLite — lastrowid),
        # чтобы id в кэше совпадали с БД и не конфликтовали с параллельными
        # вставками другого процесса.
        if not new_rows.empty:
            new_rows = new_rows.reindex(columns=[c for c in SPLIT_PRICES_COLS if c != 'id'])
            new_rows = new_rows.fillna({'price_no_vat': 0.0, 'price_vat': 0.0})
            real_ids = []
            for rec in new_rows.to_dict('records'):
                row = {c: rec[c] for c in new_rows.columns}
                real_ids.append(self._execute_with_retry(
                    self._insert_row_get_id, 'split_prices', row))
            new_rows.insert(0, 'id', real_ids)

        combined = (pd.concat([kept, new_rows], ignore_index=True)
                    if not new_rows.empty else kept)
        combined = combined.reindex(columns=SPLIT_PRICES_COLS)

        self.split_prices_cache = combined
        self.split_prices_dirty = True
        return {'added': added_count, 'updated': updated_count, 'removed': removed_count}

    def save_split_prices_now(self):
        """Сохраняет справочник цен, применяя зарегистрированную дельту.

        В отличие от прежней полной перезаписи (``DELETE FROM split_prices`` +
        пакетный INSERT) здесь пишутся только реально изменённые строки, а
        немедленные вставки новых позиций уже выполнены в
        ``update_split_prices_incremental``. Это исключает затирание записей,
        добавленных другим пользователем.
        """
        if self.split_prices_cache is None:
            self.split_prices_cache = pd.DataFrame(columns=SPLIT_PRICES_COLS)

        # Применяем pending-дельту (обновления/удаления); вставки уже в БД.
        self._save_to_sqlite()
        # Фиксируем немедленные вставки даже при пустом реестре.
        self.conn.commit()
        self.split_prices_dirty = False

    def clear_split_prices(self):
        """Очищает справочник цен из сплит-формы (регистрирует удаления)."""
        if self.split_prices_cache is not None and not self.split_prices_cache.empty:
            for rid in self.split_prices_cache['id'].astype(int).tolist():
                self._register_delete('split_prices', int(rid))
        self.split_prices_cache = pd.DataFrame(columns=SPLIT_PRICES_COLS)
        self.split_prices_dirty = True

    def add_split_price(self, code: str, name: str, unit: str, price_no_vat: float,
                        price_vat: float, kind: str = '', group_code: str = '',
                        group_name: str = '') -> int:
        """Добавляет одну позицию в справочник цен (id генерирует SQLite).

        Args:
            code (str): код ресурса из сплит-формы.
            name (str): наименование.
            unit (str): единица измерения.
            price_no_vat (float): цена без НДС.
            price_vat (float): цена с НДС 22%.
            kind (str): тип позиции ('материал'/'машина').
            group_code (str): номер группы однородных ресурсов.
            group_name (str): наименование группы.

        Returns:
            int: id новой записи.
        """
        if self.split_prices_cache is None:
            self.split_prices_cache = pd.DataFrame(columns=SPLIT_PRICES_COLS)
        row = {'code': code, 'name': name, 'unit': unit,
               'price_no_vat': price_no_vat, 'price_vat': price_vat,
               'kind': kind, 'group_code': group_code, 'group_name': group_name}
        new_id = self._execute_with_retry(self._insert_row_get_id, 'split_prices', row)
        self.split_prices_cache = self._append_row(
            self.split_prices_cache,
            [new_id, code, name, unit, price_no_vat, price_vat, kind, group_code, group_name])
        self.split_prices_dirty = True
        return new_id

    def delete_split_price(self, price_id: int):
        """Удаляет позицию справочника цен по id (регистрирует удаление).

        Args:
            price_id (int): id записи для удаления.
        """
        if self.split_prices_cache is None:
            return
        self.split_prices_cache = self.split_prices_cache[self.split_prices_cache['id'] != price_id]
        self._register_delete('split_prices', int(price_id))
        self.split_prices_dirty = True

    def search_split_prices(self, query: str = '', kind: str = '') -> pd.DataFrame:
        """Ищет позиции справочника цен по коду, названию или группе.

        Когда кэш справочника записан в SQLite (нет несохранённых изменений),
        фильтр выполняется SQL-запросом с индексами — это быстрее перебора
        pandas на больших объёмах (47k+ строк). При наличии несохранённых
        изменений фильтр выполняется по кэшу, чтобы результат был актуальным.

        Args:
            query (str): поисковый запрос (регистронезависимая подстрока).
                Пустая строка — не ограничивать результат по тексту.
            kind (str): фильтр по типу ('материал', 'машина') или '' — все.

        Returns:
            pd.DataFrame: найденные строки справочника цен.
        """
        q = (query or '').strip().lower()

        # Фильтр в памяти нужен, если есть несохранённые изменения кэша или
        # SQLite-таблица ещё не готова.
        if self.split_prices_dirty or self.conn is None:
            return self._filter_split_prices_df(self.get_split_prices(), q, kind)

        sql = "SELECT * FROM split_prices"
        conditions, params = [], []
        if kind:
            conditions.append("kind = ?")
            params.append(kind)
        if q:
            # Экранируем спецсимволы LIKE (% и _): иначе поиск «100%» или
            # «марка_1» вёл бы себя как шаблон, а не как подстрока.
            escaped = (q.replace("\\", "\\\\")
                        .replace("%", "\\%")
                        .replace("_", "\\_"))
            like = f"%{escaped}%"
            conditions.append(
                "(lower(name) LIKE ? ESCAPE '\\' OR lower(code) LIKE ? ESCAPE '\\' "
                "OR lower(group_name) LIKE ? ESCAPE '\\')")
            params += [like, like, like]
        if conditions:
            sql += " WHERE " + " AND ".join(conditions)
        sql += " ORDER BY id"

        try:
            df = pd.read_sql_query(sql, self.conn, params=params)
        except sqlite3.Error:
            logger.exception("Ошибка SQL-поиска по справочнику цен, фильтр в памяти")
            return self._filter_split_prices_df(self.get_split_prices(), q, kind)

        # Гарантируем наличие всех колонок модели при пустом результате
        for col in SPLIT_PRICES_COLS:
            if col not in df.columns:
                df[col] = ''
        return df[SPLIT_PRICES_COLS]

    @staticmethod
    def _filter_split_prices_df(df: pd.DataFrame, q: str, kind: str) -> pd.DataFrame:
        """Фильтрует DataFrame справочника цен в памяти (запасной путь).

        Args:
            df (pd.DataFrame): строки справочника цен.
            q (str): нижний регистр поискового запроса (пусто — без фильтра).
            kind (str): фильтр по типу или ''.

        Returns:
            pd.DataFrame: отфильтрованные строки.
        """
        if df.empty:
            return df
        if kind:
            df = df[df['kind'].astype(str) == kind]
        if q:
            # regex=False: запрос — обычная подстрока. Раньше «[» или «(»
            # роняли поиск с ошибкой «unterminated character set».
            mask = (df['name'].astype(str).str.lower().str.contains(q, na=False, regex=False)
                    | df['code'].astype(str).str.lower().str.contains(q, na=False, regex=False)
                    | df['group_name'].astype(str).str.lower().str.contains(q, na=False, regex=False))
            df = df[mask]
        return df

    # -------------------------------------------------------------------------
    # Методы для обратной совместимости
    # -------------------------------------------------------------------------

    def get_legacy_dataframe(self) -> pd.DataFrame:
        """Возвращает данные в старом плоском формате для совместимости.
        
        Преобразует нормализованные таблицы (works, materials, work_materials)
        в плоский DataFrame с LEGACY_COLS. Работы без материалов возвращаются
        с '-' в поле 'Материал'.
        
        Returns:
            pd.DataFrame: DataFrame в старом формате (LEGACY_COLS).
        """
        if self.works_cache.empty:
            return pd.DataFrame(columns=LEGACY_COLS)

        result = []
        for _, work in self.works_cache.iterrows():
            work_id = work['id']
            mask = self.work_materials_cache['work_id'] == work_id
            links = self.work_materials_cache[mask]

            if links.empty:
                # Работа без материалов — возвращаем строку с '-'
                result.append({
                    'Работа': work['name'], 'Ед_изм_раб': work['unit'],
                    'Материал': '-', 'Ед_изм': '-',
                    'Расход_1': 0.0, 'Цена_мат_1': 0.0, 'Цена_раб_1': work['price_1'],
                    'Расход_2': 0.0, 'Цена_мат_2': 0.0, 'Цена_раб_2': work['price_2']
                })
            else:
                for _, link in links.iterrows():
                    matched = self.materials_cache[
                        self.materials_cache['id'] == link['material_id']]
                    if matched.empty:
                        # Висячая связь — пропускаем, чтобы не ронять выгрузку.
                        logger.warning(
                            "Связь ссылается на отсутствующий материал id=%s",
                            link['material_id'])
                        continue
                    mat = matched.iloc[0]
                    result.append({
                        'Работа': work['name'], 'Ед_изм_раб': work['unit'],
                        'Материал': mat['name'], 'Ед_изм': mat['unit'],
                        'Расход_1': link['consumption_1'], 'Цена_мат_1': mat['price_1'], 'Цена_раб_1': work['price_1'],
                        'Расход_2': link['consumption_2'], 'Цена_мат_2': mat['price_2'], 'Цена_раб_2': work['price_2']
                    })

        return pd.DataFrame(result, columns=LEGACY_COLS)

    def save_legacy_dataframe(self, df: pd.DataFrame):
        """Добавляет или обновляет записи из legacy DataFrame в нормализованной БД.
        
        Проходит по строкам переданного DataFrame и для каждой строки:
        - находит или создаёт работу
        - находит или создаёт материал
        - создаёт или обновляет связь между ними
        
        Args:
            df (pd.DataFrame): DataFrame в старом плоском формате (LEGACY_COLS).
        """
        for _, row in df.iterrows():
            work_name = str(row['Работа']).strip()
            if not work_name:
                continue
            mat_name = str(row['Материал']).strip()

            unit_w = str(row['Ед_изм_раб']).strip()
            price_w1 = _safe_float(row.get('Цена_раб_1'))
            price_w2 = _safe_float(row.get('Цена_раб_2'))

            work = self.get_work_by_name(work_name)
            if work is None:
                work_id = self.add_work(work_name, unit_w, price_w1, price_w2)
            else:
                work_id = int(work['id'])
                self.update_work(work_id, unit=unit_w, price_1=price_w1, price_2=price_w2)

            if mat_name not in ('', '-', '0', 'nan'):
                unit_m = str(row['Ед_изм']).strip()
                price_m1 = _safe_float(row.get('Цена_мат_1'))
                price_m2 = _safe_float(row.get('Цена_мат_2'))

                mat = self.get_material_by_name(mat_name)
                if mat is None:
                    mat_id = self.add_material(mat_name, unit_m, price_m1, price_m2)
                else:
                    mat_id = int(mat['id'])
                    self.update_material(mat_id, unit=unit_m, price_1=price_m1, price_2=price_m2)

                cons1 = float(row['Расход_1']) if pd.notna(row['Расход_1']) else 0.0
                cons2 = float(row['Расход_2']) if pd.notna(row['Расход_2']) else 0.0
                self.add_work_material_link(work_id, mat_id, cons1, cons2)

        self._save_to_sqlite()

    # -------------------------------------------------------------------------
    # Поиск и фильтрация
    # -------------------------------------------------------------------------

    def search_works(self, query: str) -> pd.DataFrame:
        """Ищет работы по подстроке в названии (без учёта регистра).
        
        Args:
            query (str): поисковый запрос.
            
        Returns:
            pd.DataFrame: строки, содержащие запрос в названии.
        """
        mask = self.works_cache['name'].str.lower().str.contains(
            query.lower(), na=False, regex=False)
        return self.works_cache[mask]

    def search_materials(self, query: str) -> pd.DataFrame:
        """Ищет материалы по подстроке в названии (без учёта регистра).
        
        Args:
            query (str): поисковый запрос.
            
        Returns:
            pd.DataFrame: строки, содержащие запрос в названии.
        """
        mask = self.materials_cache['name'].str.lower().str.contains(
            query.lower(), na=False, regex=False)
        return self.materials_cache[mask]

    def get_works_by_material(self, material_name: str) -> pd.DataFrame:
        """Находит все работы, к которым привязан указанный материал.
        
        Args:
            material_name (str): название материала для поиска.
            
        Returns:
            pd.DataFrame: DataFrame с найденными работами. Пустой DataFrame, если материал не найден.
        """
        mat = self.get_material_by_name(material_name)
        if mat is None:
            return pd.DataFrame()

        mat_id = mat['id']
        mask = self.work_materials_cache['material_id'] == mat_id
        work_ids = self.work_materials_cache[mask]['work_id'].unique()
        return self.works_cache[self.works_cache['id'].isin(work_ids)]

    # -------------------------------------------------------------------------
    # Закрытие соединения
    # -------------------------------------------------------------------------

    def close(self):
        """Закрывает соединение с SQLite и сохраняет изменения.

        Вызывает flush() для сохранения всех изменённых данных перед закрытием.
        Повторный вызов безопасен (соединение закрывается один раз). При первом
        закрытии снимает регистрацию ``atexit``, чтобы закрытые экземпляры не
        накапливались в реестре при переключении баз.
        """
        if getattr(self, "_closed", False):
            return
        try:
            atexit.unregister(self._close_at_exit)
        except Exception:
            pass
        try:
            self.flush()
        except Exception:
            logger.exception("Ошибка сохранения БД при закрытии")
        if self.conn:
            try:
                self.conn.close()
            except Exception:
                logger.exception("Ошибка закрытия соединения SQLite")
        self._closed = True

    def _close_at_exit(self):
        """Закрывает БД при завершении процесса (регистрируется в atexit).

        Заменяет прежний ``__del__``: гарантирует сохранение данных и закрытие
        соединения без риска обращения к уже частично разрушенным объектам.
        """
        try:
            self.close()
        except Exception:
            logger.exception("Ошибка закрытия БД при выходе из процесса")

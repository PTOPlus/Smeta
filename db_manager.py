# -*- coding: utf-8 -*-
"""
db_manager.py
Менеджер базы данных с кэшированием в памяти и нормализованной структурой.
Использует SQLite для хранения данных (быстрое чтение/запись, поддержка связей).
"""
import atexit
import os
import sqlite3
from contextlib import contextmanager
from datetime import datetime

import pandas as pd
from typing import Optional, Dict

from app_logging import get_logger

logger = get_logger("db_manager")

# Сколько резервных копий БД хранить (с меткой времени).
BACKUP_KEEP = 5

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
        self.conn = sqlite3.connect(self.sqlite_path)
        self.conn.execute("PRAGMA journal_mode=WAL")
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
        # 1. Если SQLite уже существует — просто загружаем данные
        if os.path.exists(self.sqlite_path):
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

            CREATE INDEX IF NOT EXISTS idx_works_name ON works(name);
            CREATE INDEX IF NOT EXISTS idx_materials_name ON materials(name);
            CREATE INDEX IF NOT EXISTS idx_wm_work ON work_materials(work_id);
            CREATE INDEX IF NOT EXISTS idx_wm_material ON work_materials(material_id);
            CREATE INDEX IF NOT EXISTS idx_split_code ON split_prices(code);
            CREATE INDEX IF NOT EXISTS idx_split_kind ON split_prices(kind);
        """)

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

        # Читаем таблицы
        self.works_cache = pd.read_sql_query("SELECT * FROM works", self.conn)
        self.materials_cache = pd.read_sql_query("SELECT * FROM materials", self.conn)
        self.work_materials_cache = pd.read_sql_query("SELECT * FROM work_materials", self.conn)
        self.split_prices_cache = pd.read_sql_query("SELECT * FROM split_prices", self.conn)

        # Убедимся, что колонка round_up присутствует (для старых БД после ALTER)
        if 'round_up' not in self.work_materials_cache.columns:
            self.work_materials_cache['round_up'] = 0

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

        required_cols = ['Работа', 'Ед_изм_раб', 'Цена_раб_1', 'Цена_раб_2']
        if not all(col in df.columns for col in required_cols):
            logger.warning("Неверный формат Excel, создаём пустую БД: %s", self.legacy_path)
            self._create_empty_db()
            return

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
        и режимом WAL). Хранится не более ``BACKUP_KEEP`` последних копий.
        """
        if not os.path.exists(self.sqlite_path):
            return
        try:
            ts = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
            bak_path = f"{self.sqlite_path}.{ts}.bak"
            dst = sqlite3.connect(bak_path)
            try:
                self.conn.backup(dst)
            finally:
                dst.close()
            self._prune_backups()
            self._dirty_since_backup = False
        except Exception:
            logger.exception("Не удалось создать резервную копию БД")

    def _prune_backups(self):
        """Удаляет старые резервные копии, оставляя последние ``BACKUP_KEEP``."""
        import glob
        try:
            backups = sorted(glob.glob(self.sqlite_path + ".*.bak"))
            for old in backups[:-BACKUP_KEEP]:
                try:
                    os.remove(old)
                except OSError:
                    logger.warning("Не удалось удалить старый бэкап: %s", old)
        except Exception:
            logger.exception("Ошибка очистки старых резервных копий")

    def _save_to_sqlite(self, force: bool = False):
        """Сохраняет изменённые кэшированные данные в SQLite.
        
        Перед записью создаёт резервную копию существующего .db файла.
        Отключает foreign keys на время перезаписи таблиц, затем включает обратно.
        Сбрасывает все dirty-флаги после успешного сохранения.
        
        Args:
            force (bool): записать все таблицы независимо от dirty-флагов
                (используется при создании и миграции базы).
        """
        os.makedirs(self.db_folder, exist_ok=True)

        # Бэкап — только при force (создание/миграция) или при явном flush() на выходе. 
        # Одиночное удаление/добавление не должно плодить .bak на каждое действие. 
        if force: 
            self._backup_database()

        self._create_tables()

        # ВАЖНО: отключаем foreign keys для корректной замены таблиц
        self.conn.execute("PRAGMA foreign_keys=OFF")

        def write_table(cache, table_name, columns):
            """Пишет только dirty-таблицу: INSERT новых, UPDATE изменённых, DELETE удалённых.

            Раньше здесь была полная перезапись (`to_sql(if_exists='replace')`),
            из-за чего при добавлении одной работы переписывались и 47k строк
            `split_prices`. Теперь дельта считается по первичному ключу, а для
            таблиц с составным ключом (`work_materials`) используется отдельный
            `_upsert_composite`.
            """
            if cache is None:
                return
            # Первичный ключ по имени таблицы — не хардкодить в 4 местах
            key_map = {
                "works": "id",
                "materials": "id",
                "work_materials": ("work_id", "material_id"),
                "split_prices": "id",
            }
            key = key_map.get(table_name, "id")
            if isinstance(key, tuple):
                self._upsert_composite(cache, table_name, key)
            else:
                self._upsert_table(cache, table_name, key)

        try:
            if force or self.works_dirty:
                write_table(self.works_cache, 'works', WORKS_COLS)

            if force or self.materials_dirty:
                write_table(self.materials_cache, 'materials', MATERIALS_COLS)

            if force or self.work_materials_dirty:
                write_table(self.work_materials_cache, 'work_materials', WORK_MATERIALS_COLS)

            if force or self.split_prices_dirty:
                write_table(self.split_prices_cache, 'split_prices', SPLIT_PRICES_COLS)
        finally:
            self.conn.execute("PRAGMA foreign_keys=ON")

        self.conn.commit()

        # Если была запись (dirty-флаги были выставлены) — отмечаем, что
        # с момента последнего бэкапа данные менялись. flush() на выходе
        # создаст резервную копию один раз.
        if (self.works_dirty or self.materials_dirty
                or self.work_materials_dirty or self.split_prices_dirty):
            self._dirty_since_backup = True

        self.works_dirty = False
        self.materials_dirty = False
        self.work_materials_dirty = False
        self.split_prices_dirty = False

    def _delete_rows_by_key(self, table_name: str, key_col: str, keys: list):
        """Точечно удаляет строки таблицы по списку значений первичного ключа.""" 
        if not keys: 
            return 
        placeholders = ",".join("?" * len(keys)) 
        self.conn.execute( f"DELETE FROM {table_name} WHERE {key_col} IN ({placeholders})", keys, ) 
    
    def _upsert_table(self, cache: pd.DataFrame, table_name: str, key_col: str):
        """Синхронизирует таблицу SQLite с кэшем целиком дельтой.

        В отличие от наивно-дельтового подхода (только INSERT новых и DELETE
        удалённых) здесь обрабатываются и ИЗМЕНЁННЫЕ строки: для каждого id,
        присутствующего и в кэше, и в таблице, сравнивается содержимое и при
        расхождении выполняется UPDATE. Без этого правки цен/названий
        (`update_work`, `update_material`) терялись при перезаписи.

        Args:
            cache (pd.DataFrame): актуальное состояние таблицы в памяти.
            table_name (str): имя таблицы SQLite.
            key_col (str): имя первичного ключа.
        """
        self.conn.commit()  # закрываем висящую транзакцию перед чтением

        cols = [c for c in cache.columns if c != key_col] if cache is not None else []

        if cache is None or cache.empty:
            # Кэш пуст — чистим таблицу (пользователь очистил справочник)
            self.conn.execute(f"DELETE FROM {table_name}")
            return

        # Что есть в БД сейчас — читаем все колонки, чтобы корректно
        # обнаружить изменённые строки (сравнение по значениям, а не по id)
        try:
            existing = pd.read_sql_query(f"SELECT * FROM {table_name}", self.conn)
        except sqlite3.Error:
            logger.exception("Не удалось прочитать %s для синхронизации", table_name)
            existing = pd.DataFrame(columns=[key_col] + cols)

        existing_keys = set(existing[key_col].tolist()) if not existing.empty else set()
        cache_keys = set(cache[key_col].tolist())

        removed_keys = existing_keys - cache_keys
        new_keys = cache_keys - existing_keys

        if removed_keys:
            self._delete_rows_by_key(table_name, key_col, list(removed_keys))

        # Изменённые — id присутствуют везде, но значения колонок различаются
        changed_keys = set()
        if existing.empty or not cols:
            common = set()
        else:
            common = existing_keys & cache_keys
            if common:
                cmp_cols = [c for c in cols if c in existing.columns]
                ex = existing[existing[key_col].isin(common)][[key_col] + cmp_cols]
                ca = cache[cache[key_col].isin(common)][[key_col] + cmp_cols]
                merged = ex.merge(ca, on=key_col, suffixes=('_db', '_new'), how='inner')
                for c in cmp_cols:
                    db_vals = merged[f'{c}_db']
                    new_vals = merged[f'{c}_new']
                    diff = ~((db_vals == new_vals) | (db_vals.isna() & new_vals.isna()))
                    if diff.any():
                        changed_keys.update(merged.loc[diff, key_col].tolist())

        if new_keys or changed_keys:
            touched = cache[cache[key_col].isin(new_keys | changed_keys)]
            if not touched.empty:
                placeholders = ",".join("?" * len(touched.columns))
                col_list = ",".join(touched.columns)
                rows = [tuple(r) for r in touched.itertuples(index=False, name=None)]
                # INSERT OR REPLACE перекрывает и новые, и изменённые строки
                self.conn.executemany(
                    f"INSERT OR REPLACE INTO {table_name} ({col_list}) VALUES ({placeholders})",
                    rows,
                )

    def _upsert_composite(self, cache: pd.DataFrame, table_name: str, keys: tuple):
        """Синхронизирует таблицу с составным первичным ключом (work_materials).

        Обрабатывает новые, изменённые и удалённые связи. Сравнение идёт по
        составному ключу (work_id, material_id), поэтому изменение нормы
        расхода существующей связи попадает в SQLite, а не теряется.

        Args:
            cache (pd.DataFrame): актуальное состояние связей в памяти.
            table_name (str): имя таблицы SQLite.
            keys (tuple): пара имён колонок составного ключа.
        """
        self.conn.commit()

        if cache is None or cache.empty:
            self.conn.execute(f"DELETE FROM {table_name}")
            return

        try:
            existing = pd.read_sql_query(f"SELECT * FROM {table_name}", self.conn)
        except sqlite3.Error:
            logger.exception("Не удалось прочитать %s для синхронизации", table_name)
            existing = pd.DataFrame(columns=list(cache.columns))

        key_list = list(keys)
        ex_pairs = set(zip(existing[keys[0]], existing[keys[1]])) if not existing.empty else set()
        ca_pairs = set(zip(cache[keys[0]], cache[keys[1]]))

        removed = ex_pairs - ca_pairs
        if removed:
            self.conn.executemany(
                f"DELETE FROM {table_name} WHERE {keys[0]}=? AND {keys[1]}=?",
                list(removed),
            )

        new_pairs = ca_pairs - ex_pairs

        # Изменённые: ключ есть с обеих сторон, но значения колонок различаются
        changed_pairs = set()
        val_cols = [c for c in cache.columns if c not in keys]
        if val_cols and (ex_pairs & ca_pairs):
            ex_m = existing.merge(cache, on=key_list, suffixes=('_db', '_new'), how='inner')
            for c in val_cols:
                db_v, new_v = ex_m[f'{c}_db'], ex_m[f'{c}_new']
                diff = ~((db_v == new_v) | (db_v.isna() & new_v.isna()))
                if diff.any():
                    changed_pairs.update(zip(ex_m.loc[diff, keys[0]], ex_m.loc[diff, keys[1]]))

        write_pairs = new_pairs | changed_pairs
        if write_pairs:
            mask = list(zip(cache[keys[0]], cache[keys[1]]))
            sub = cache[[p in write_pairs for p in mask]]
            if not sub.empty:
                placeholders = ",".join("?" * len(sub.columns))
                col_list = ",".join(sub.columns)
                self.conn.executemany(
                    f"INSERT OR REPLACE INTO {table_name} ({col_list}) VALUES ({placeholders})",
                    [tuple(r) for r in sub.itertuples(index=False, name=None)],
                )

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

    def get_work_by_name(self, name: str) -> Optional[pd.Series]:
        """Находит работу в кэше по точному совпадению имени.
        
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
        pos = self._works_index.get(str(name).strip())
        return self.works_cache.iloc[pos] if pos is not None else None

    @staticmethod
    def _build_name_index(df: pd.DataFrame) -> dict:
        """Строит словарь «нормализованное имя → позиция (iloc)».

        При дубликатах имён сохраняется первая позиция — это повторяет
        прежнее поведение ``result.iloc[0]``.

        Args:
            df (pd.DataFrame): таблица с колонкой 'name'.

        Returns:
            dict: отображение имени (str.strip) на позицию строки.
        """
        if df is None or df.empty:
            return {}
        names = df['name'].astype(str).str.strip().tolist()
        index = {}
        for pos, n in enumerate(names):
            if n not in index:
                index[n] = pos
        return index

    def add_work(self, name: str, unit: str, price_1: float, price_2: float) -> int:
        """Добавляет новую работу в кэш и помечает его как изменённый.
        
        Использует df.loc[len(df)] для O(1) вставки без копирования DataFrame.
        
        Args:
            name (str): название работы.
            unit (str): единица измерения.
            price_1 (float): цена варианта 1.
            price_2 (float): цена варианта 2.
            
        Returns:
            int: id вновь созданной работы.
        """
        new_id = int(self.works_cache['id'].max()) + 1 if not self.works_cache.empty else 1
        self.works_cache.loc[len(self.works_cache)] = [
            new_id, name, unit, price_1, price_2
        ]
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
        self.works_dirty = True
        self._works_index = None
        self._persist()

    def delete_work(self, work_id: int):
        """Удаляет работу и все её связи из кэша.
        
        Args:
            work_id (int): id работы для удаления.
        """
        self.works_cache = self.works_cache[self.works_cache['id'] != work_id] 
        self.work_materials_cache = self.work_materials_cache[ 
            self.work_materials_cache['work_id'] != work_id] 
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
        pos = self._materials_index.get(str(name).strip())
        return self.materials_cache.iloc[pos] if pos is not None else None

    def add_material(self, name: str, unit: str, price_1: float, price_2: float) -> int:
        """Добавляет новый материал в кэш и помечает его как изменённый.
        
        Использует df.loc[len(df)] для O(1) вставки без копирования DataFrame.
        
        Args:
            name (str): название материала.
            unit (str): единица измерения.
            price_1 (float): цена варианта 1.
            price_2 (float): цена варианта 2.
            
        Returns:
            int: id вновь созданного материала.
        """
        new_id = int(self.materials_cache['id'].max()) + 1 if not self.materials_cache.empty else 1
        self.materials_cache.loc[len(self.materials_cache)] = [
            new_id, name, unit, price_1, price_2
        ]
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
        self.materials_dirty = True
        self._materials_index = None
        self._persist()

    def delete_material(self, material_id: int):
        """Удаляет материал и все его связи из кэша.
        
        Args:
            material_id (int): id материала для удаления.
        """
        self.materials_cache = self.materials_cache[ 
            self.materials_cache['id'] != material_id] 
        self.work_materials_cache = self.work_materials_cache[ 
            self.work_materials_cache['material_id'] != material_id] 
        self.materials_dirty = True 
        self.work_materials_dirty = True
        self._materials_index = None
        self._persist()

    def upsert_materials_bulk(self, items: list) -> tuple:
        """Пакетно добавляет или обновляет материалы (без зависания на больших объёмах).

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
            names = df['name'].astype(str).str.strip().tolist()
            for pos, n in enumerate(names):
                if n not in existing:
                    existing[n] = int(ids[pos])

        new_id = int(df['id'].max()) + 1 if not df.empty else 1
        to_add = []
        updates = {}

        for it in items:
            name = str(it.get('name', '')).strip()
            if not name:
                continue
            unit = str(it.get('unit', '')).strip()
            p1 = float(it.get('price_1', 0.0) or 0.0)
            p2 = float(it.get('price_2', 0.0) or 0.0)
            if name in existing:
                updates[existing[name]] = (unit, p1, p2)
            else:
                existing[name] = new_id
                to_add.append({
                    'id': new_id, 'name': name, 'unit': unit,
                    'price_1': p1, 'price_2': p2,
                })
                new_id += 1

        if updates:
            upd = pd.DataFrame([
                {'id': mid, 'unit': vals[0], 'price_1': vals[1], 'price_2': vals[2]}
                for mid, vals in updates.items()
            ]).set_index('id')
            base = df.set_index('id')
            base.update(upd)
            self.materials_cache = base.reset_index()[MATERIALS_COLS]
            df = self.materials_cache

        if to_add:
            self.materials_cache = pd.concat(
                [df, pd.DataFrame(to_add, columns=MATERIALS_COLS)], ignore_index=True)

        self.materials_dirty = True
        self._materials_index = None
        self._persist()
        return len(to_add), len(updates)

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
        """
        work = self.get_work_by_name(work_name)
        if work is None:
            return None

        work_id = work['id']
        mask = self.work_materials_cache['work_id'] == work_id
        links = self.work_materials_cache[mask]

        materials = []
        for _, link in links.iterrows():
            mat = self.materials_cache[self.materials_cache['id'] == link['material_id']].iloc[0]
            materials.append({
                'name': mat['name'], 'unit': mat['unit'],
                'price_1': mat['price_1'], 'price_2': mat['price_2'],
                'consumption_1': link['consumption_1'], 'consumption_2': link['consumption_2'],
                'round_up': bool(link.get('round_up', 0))
            })

        return {'work': work, 'materials': materials}

    def add_work_material_link(self, work_id: int, material_id: int, consumption_1: float, consumption_2: float, round_up: bool = False):
        """Добавляет или обновляет связь между работой и материалом.
        
        Если связь уже существует — обновляет нормы расхода. Иначе создаёт новую.
        
        Args:
            work_id (int): id работы.
            material_id (int): id материала.
            consumption_1 (float): норма расхода варианта 1.
            consumption_2 (float): норма расхода варианта 2.
            round_up (bool): округлять объём вверх до целого.
        """
        mask = (self.work_materials_cache['work_id'] == work_id) & (self.work_materials_cache['material_id'] == material_id)

        if mask.any():
            self.work_materials_cache.loc[mask, 'consumption_1'] = consumption_1
            self.work_materials_cache.loc[mask, 'consumption_2'] = consumption_2
            self.work_materials_cache.loc[mask, 'round_up'] = int(round_up)
        else:
            self.work_materials_cache.loc[len(self.work_materials_cache)] = [
                work_id, material_id, consumption_1, consumption_2, int(round_up)
            ]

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
        self.work_materials_dirty = True
        self._persist()

    def delete_work_material_links_by_work(self, work_id: int):
        """Удаляет ВСЕ связи материалов для указанной работы.
        
        Используется при редактировании работы — сначала удаляются старые
        связи, затем создаются новые.
        
        Args:
            work_id (int): id работы, связи которой нужно удалить.
        """
        self.work_materials_cache = self.work_materials_cache[self.work_materials_cache['work_id'] != work_id]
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

        Args:
            records (list[dict]): список записей с ключами code, name, unit,
                price_no_vat, price_vat, kind, group_code, group_name.

        Returns:
            int: количество записей, загруженных в справочник.
        """
        if records:
            df = pd.DataFrame(records)
            df.insert(0, 'id', range(1, len(df) + 1))
            for col in SPLIT_PRICES_COLS:
                if col not in df.columns:
                    df[col] = 0.0 if col in ('price_no_vat', 'price_vat') else ''
            self.split_prices_cache = df[SPLIT_PRICES_COLS].copy()
        else:
            self.split_prices_cache = pd.DataFrame(columns=SPLIT_PRICES_COLS)
        self.split_prices_dirty = True
        return len(self.split_prices_cache)

    def update_split_prices_incremental(self, records: list) -> Dict:
        """Инкрементально обновляет справочник цен из сплит-формы.

        Сравнивает записи по уникальному полю ``code``: добавляет новые
        позиции, обновляет изменённые, удаляет отсутствующие в файле.
        Пересчитывает ``id`` после обновлений.

        Реализация векторизована (без цикла по записям): для 47k строк
        обновление занимает доли секунды вместо минут.

        Args:
            records (list[dict]): новые записи из сплит-формы с ключами
                code, name, unit, price_no_vat, price_vat, kind,
                group_code, group_name.

        Returns:
            dict: статистика обновлений ``{added, updated, removed}``.
        """
        if self.split_prices_cache is None:
            self.split_prices_cache = pd.DataFrame(columns=SPLIT_PRICES_COLS)

        update_cols = ('name', 'unit', 'price_no_vat', 'price_vat',
                       'kind', 'group_code', 'group_name')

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

        # --- Оставляем только существующие записи, чей код есть во входящих ---
        if existing.empty:
            kept = existing.copy()
            removed_count = 0
        else:
            mask_keep = existing['code'].isin(incoming_codes)
            removed_count = int((~mask_keep).sum())
            kept = existing[mask_keep].copy()
        kept = kept.drop_duplicates('code', keep='first')

        # --- Обновляем совпавшие и добавляем новые ---
        if not kept.empty:
            kept_idx = kept.set_index('code')
            inc_idx = inc.set_index('code')
            common = kept_idx.index.intersection(inc_idx.index)
            for col in update_cols:
                kept_idx.loc[common, col] = inc_idx.loc[common, col]
            updated_count = int(len(common))
            new_codes = inc_idx.index.difference(kept_idx.index)
            new_rows = inc_idx.loc[new_codes].reset_index()
            kept = kept_idx.reset_index()
        else:
            updated_count = 0
            new_rows = inc.reset_index(drop=True)

        added_count = int(len(new_rows))

        combined = (pd.concat([kept, new_rows], ignore_index=True)
                    if not new_rows.empty else kept)
        combined = combined.reindex(columns=SPLIT_PRICES_COLS)
        if not combined.empty:
            combined['id'] = range(1, len(combined) + 1)

        self.split_prices_cache = combined
        self.split_prices_dirty = True
        return {'added': added_count, 'updated': updated_count, 'removed': removed_count}

    def save_split_prices_now(self):
        """Заменяет таблицу split_prices в SQLite прямым пакетным INSERT.

        Быстрее и корректнее, чем `to_sql(if_exists='replace')`: вставка занимает
        сотые доли секунды (время определяет только commit на медленном носителе),
        а схема таблицы с PRIMARY KEY сохраняется. Сбрасывает dirty-флаг.
        """
        if self.split_prices_cache is None:
            self.split_prices_cache = pd.DataFrame(columns=SPLIT_PRICES_COLS)

        cols = SPLIT_PRICES_COLS
        rows = list(self.split_prices_cache[cols].itertuples(index=False, name=None))

        self.conn.execute("DELETE FROM split_prices")
        if rows:
            self.conn.executemany(
                "INSERT INTO split_prices (id, code, name, unit, price_no_vat,"
                " price_vat, kind, group_code, group_name)"
                " VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)",
                rows,
            )
        self.conn.commit()
        self.split_prices_dirty = False

    def clear_split_prices(self):
        """Очищает справочник цен из сплит-формы."""
        self.split_prices_cache = pd.DataFrame(columns=SPLIT_PRICES_COLS)
        self.split_prices_dirty = True

    def add_split_price(self, code: str, name: str, unit: str, price_no_vat: float,
                        price_vat: float, kind: str = '', group_code: str = '',
                        group_name: str = '') -> int:
        """Добавляет одну позицию в справочник цен.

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
        new_id = int(self.split_prices_cache['id'].max()) + 1 if not self.split_prices_cache.empty else 1
        self.split_prices_cache.loc[len(self.split_prices_cache)] = [
            new_id, code, name, unit, price_no_vat, price_vat, kind, group_code, group_name,
        ]
        self.split_prices_dirty = True
        return new_id

    def delete_split_price(self, price_id: int):
        """Удаляет позицию справочника цен по id.

        Args:
            price_id (int): id записи для удаления.
        """
        if self.split_prices_cache is None:
            return
        self.split_prices_cache = self.split_prices_cache[self.split_prices_cache['id'] != price_id]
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
            like = f"%{q}%"
            conditions.append(
                "(lower(name) LIKE ? OR lower(code) LIKE ? OR lower(group_name) LIKE ?)")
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
            mask = (df['name'].astype(str).str.lower().str.contains(q, na=False)
                    | df['code'].astype(str).str.lower().str.contains(q, na=False)
                    | df['group_name'].astype(str).str.lower().str.contains(q, na=False))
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
                    mat = self.materials_cache[self.materials_cache['id'] == link['material_id']].iloc[0]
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
        mask = self.works_cache['name'].str.lower().str.contains(query.lower(), na=False)
        return self.works_cache[mask]

    def search_materials(self, query: str) -> pd.DataFrame:
        """Ищет материалы по подстроке в названии (без учёта регистра).
        
        Args:
            query (str): поисковый запрос.
            
        Returns:
            pd.DataFrame: строки, содержащие запрос в названии.
        """
        mask = self.materials_cache['name'].str.lower().str.contains(query.lower(), na=False)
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
        Повторный вызов безопасен (соединение закрывается один раз).
        """
        if getattr(self, "_closed", False):
            return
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

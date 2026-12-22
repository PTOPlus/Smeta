# -*- coding: utf-8 -*-
"""
app.py — Главный модуль приложения «Сметчик PRO» (PyQt6).
Графический интерфейс: два таба — «Составление сметы» и «Справочник».
Управление базами, черновик, настройки, экспорт/импорт.
"""
import os
import sys
import json
import getpass
import re
import math
from datetime import datetime


from PyQt6.QtWidgets import (
    QApplication, QMainWindow, QWidget, QTabWidget, QTableWidget,
    QTableWidgetItem, QVBoxLayout, QHBoxLayout, QLabel, QLineEdit,
    QPushButton, QComboBox, QMessageBox, QFileDialog, QDialog,
    QFormLayout, QHeaderView, QDoubleSpinBox, QMenu,
    QAbstractItemView, QInputDialog, QTableView, QProgressBar, QStatusBar,
)
from PyQt6.QtCore import (
    Qt, QTimer, QByteArray, QUrl, QAbstractItemModel, QItemSelectionModel,
)
from PyQt6.QtGui import QAction, QFont, QIcon, QKeySequence, QColor, QDesktopServices

from smeta_core import (
    build_work_block, rebuild_smeta, resync_smeta_with_db, compute_grand_totals,
    export_smeta_to_excel, parse_exported_sheet, parse_meta_sheet,
    to_float, apply_price_koeff, is_section, is_work, is_total, is_material, clean_name,
    SECTION_PREFIX,
    CALC_HEADERS,
    _meta_flag,
)
from split_form import export_split_prices_to_excel, KIND_MATERIAL, KIND_MACHINE
from db_manager import DatabaseManager
from app_logging import setup_logging, get_logger
from constants import (
    APP_TITLE, DRAFT_FILE, WINDOW_SIZE,
    FONT_FAMILY, FONT_SIZE, TABLE_ROW_HEIGHT,
    COL_NUM, COL_NORM1, COL_VOL1, COL_PRICE1,
    COL_COST1, COL_NORM2, COL_VOL2, COL_PRICE2, COL_COST2,
    EDITABLE_WORK, EDITABLE_MAT, COLUMN_WIDTHS_FILE, SETTINGS_FILE,
    SPLIT_DEFAULT_WIDTHS,
    UNDO_LIMIT_DEFAULT, UNDO_LIMIT_MIN, UNDO_LIMIT_MAX,
    AUTOSAVE_MODE_EVENTS, AUTOSAVE_MODE_INTERVAL,
    AUTOSAVE_INTERVAL_DEFAULT_MIN, AUTOSAVE_INTERVAL_MIN, AUTOSAVE_INTERVAL_MAX,
    AUTOSAVE_EVENTS,
)
from widgets import SplitPriceTableModel, SplitFormLoadThread
from dialogs import NewDatabaseDialog, SettingsDialog, SectionDialog, DatabaseStartupDialog
from version_sync import sync_readme_version

logger = get_logger("app")


def _cell(value, right_align=False):
    """Создаёт ячейку таблицы QTableWidget из значения.

    Args:
        value: Любое значение; приводится к строке. None даёт пустую строку.
        right_align (bool): Выровнять содержимое по правому краю (для чисел).

    Returns:
        QTableWidgetItem: Готовая ячейка для вставки в таблицу.
    """
    item = QTableWidgetItem(str(value) if value is not None else "")
    if right_align:
        item.setTextAlignment(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
    return item


def _series_value(series, column: str):
    """Возвращает значение колонки из строки DataFrame (``pd.Series``).

    В pandas 3.0 ``Series.__getitem__`` возвращает объединение типов
    (``Series | ndarray | Any``), из-за чего ``int(x['id'])`` и
    ``float(x['price_1'])`` не проходят проверку типов. Метод ``item()``
    даёт скаляр и корректно типизирован.

    Args:
        series: Строка DataFrame (``pd.Series``).
        column (str): Имя колонки.

    Returns:
        Значение ячейки в виде скаляра.
    """
    return series[column].item()


def _item(table, row: int, col: int):
    """Возвращает ячейку таблицы, сужая тип до не-None.

    ``QTableWidget.item()`` в типах PyQt6 объявлен как возвращающий
    ``QTableWidgetItem | None``. Все ячейки в приложении создаются заранее
    (при заполнении таблицы), поэтому ``None`` здесь означает ошибку
    заполнения, а не штатную ситуацию.

    Args:
        table: Таблица (QTableWidget или QTableView).
        row (int): Номер строки.
        col (int): Номер столбца.

    Returns:
        QTableWidgetItem: Ячейка с типом, исключающим ``None``.

    Raises:
        RuntimeError: Если ячейка не найдена.
    """
    item = table.item(row, col)
    if item is None:
        raise RuntimeError(f"Ячейка [{row}, {col}] не найдена")
    return item


def _parse_number_or_none(text):
    """Возвращает float, если текст корректно парсится как число, иначе None.

    Пустая строка тоже считается некорректной (``None``): очистка ячейки
    цены/нормы не должна молча превращаться в ноль. Экспоненциальная запись
    («1e», «1e10», «1E5») и прочие нечисловые наборы символов отклоняются:
    ``float()`` спокойно превращает «1e10» в 10000000000.0, что для сметы
    выглядит как опечатка пользователя.

    Разрешены: знак, цифры, один десятичный разделитель (``.`` или ``,``),
    пробелы/неразрывные пробелы как разделители разрядов.

    Args:
        text: текст из ячейки таблицы (str, число или None).

    Returns:
        float или None: число, если оно распознано, иначе None.
    """
    s = str(text if text is not None else "").strip()
    if not s:
        return None
    s = s.replace(",", ".").replace("\xa0", "").replace(" ", "")
    if not re.fullmatch(r"[+-]?(?:\d+(?:\.\d*)?|\.\d+)", s):
        return None
    try:
        num = float(s)
    except ValueError:
        return None
    # Бесконечность и NaN в смету не пишем.
    if not math.isfinite(num):
        return None
    return num


def _restore_item_text(table, row: int, col: int, text: str):
    """Восстанавливает текст ячейки без порождения сигнала cellChanged.

    Args:
        table: таблица (QTableWidget).
        row (int): номер строки.
        col (int): номер столбца.
        text (str): прежний текст ячейки.
    """
    item = table.item(row, col)
    if item is None:
        return
    table.blockSignals(True)
    item.setText(text)
    table.blockSignals(False)


def _get_base_dir() -> str:
    """Возвращает базовую директорию приложения (для settings.json и папок db/export).

    Приоритет — текущая рабочая директория. Если она недоступна (например, exe
    запущен из удалённой, переименованной или отключённой сетевой папки, из-за
    чего os.getcwd() бросает OSError), откатываемся к папке рядом с исполняемым
    файлом или скриптом, чтобы приложение не падало на старте.
    """
    try:
        return os.getcwd()
    except OSError:
        base = (os.path.dirname(sys.executable)
                if getattr(sys, "frozen", False)
                else os.path.dirname(os.path.abspath(__file__)))
        logger.warning("os.getcwd() недоступен, используется базовая директория: %s", base)
        return base


def _is_dir_writable(path: str) -> bool:
    """Проверяет, доступна ли директория для записи (создаёт её при необходимости).

    Используется при загрузке настроек: если путь из settings.json указывает на
    недоступную папку (нет прав, отключённый сетевой/съёмный диск и т. п.),
    приложение не должно использовать её — иначе падает на создании БД.

    Args:
        path (str): путь к проверяемой директории.

    Returns:
        bool: True, если директорию можно создать/в неё можно писать.
    """
    if not path:
        return False
    try:
        os.makedirs(path, exist_ok=True)
        # os.access на Windows не всегда надёжен — проверяем запись тестовым файлом
        probe = os.path.join(path, ".smeta_write_test.tmp")
        with open(probe, "w") as f:
            f.write("")
        os.remove(probe)
        return True
    except OSError:
        return False


# ---------------------------------------------------------------------------
# Пользовательские пути для локальных файлов
# ---------------------------------------------------------------------------

def _user_suffix() -> str:
    """Возвращает короткое допустимое имя пользователя для суффикса файлов."""
    try:
        user = getpass.getuser()
    except Exception:
        user = os.environ.get("USERNAME") or os.environ.get("USER") or "default"
    # санитизация: только буквы, цифры, дефис, подчёркивание
    return "".join(ch if ch.isalnum() or ch in "-_" else "_" for ch in user)


# ---------------------------------------------------------------------------
# Главное окно
# ---------------------------------------------------------------------------
class SmetaMainWindow(QMainWindow):
    """Главное окно приложения «Сметчик PRO».

    Содержит две вкладки — «Составление сметы» и «Справочник», — а также
    работу с базами данных, черновиком, настройками и экспортом/импортом Excel.
    Название окна и версия берутся из константы APP_TITLE.

    В стабах типизации уточнены те элементы, которые в типах PyQt6 объявлены
    как Optional (``menuBar()``, ``statusBar()``, ``verticalHeader()``,
    ``horizontalHeader()``, ``item()``, ``selectionModel()``): они сохраняются
    в атрибуты экземпляра с явным типом, чтобы статический анализатор не
    требовал проверок на ``None`` при каждом обращении.
    """

    # --- Стабы типизации для элементов, объявленных в PyQt6 как Optional ---
    _status: QStatusBar
    _smeta_vheader: QHeaderView
    _smeta_hheader: QHeaderView
    _extra_vheader: QHeaderView
    _extra_hheader: QHeaderView
    _works_vheader: QHeaderView
    _works_hheader: QHeaderView
    _materials_vheader: QHeaderView
    _materials_hheader: QHeaderView
    _links_vheader: QHeaderView
    _links_hheader: QHeaderView
    _split_vheader: QHeaderView
    _split_hheader: QHeaderView

    @property
    def _db(self) -> DatabaseManager:
        """Возвращает менеджер БД, сужая тип до не-None.

        ``self.db_mgr`` объявлен как ``DatabaseManager | None`` (при старте он
        может не открыться). Большинство методов работают только при открытой
        базе, поэтому вместо проверок ``if self.db_mgr is None`` в каждом из
        них используется этот property: он гарантирует анализатору не-None тип
        и бросает понятную ошибку, если соединения всё-таки нет.
        """
        if self.db_mgr is None:
            raise RuntimeError("Нет соединения с базой данных")
        return self.db_mgr

    @property
    def _smeta_viewport(self) -> QWidget:
        """Возвращает вьюпорт таблицы сметы (см. ``_require``)."""
        return self._require(self.smeta_table.viewport(), "Вьюпорт таблицы сметы")

    @property
    def _smeta_table_selection(self) -> QItemSelectionModel:
        """Возвращает модель выделения таблицы сметы (см. ``_require``)."""
        return self._require(self.smeta_table.selectionModel(),
                             "Модель выделения таблицы сметы")

    @property
    def _split_table_selection(self) -> QItemSelectionModel:
        """Возвращает модель выделения таблицы сплит-формы (см. ``_require``)."""
        return self._require(self.split_table.selectionModel(),
                             "Модель выделения сплит-формы")

    @property
    def _extra_viewport(self) -> QWidget:
        """Возвращает вьюпорт таблицы доп. расходов (см. ``_require``)."""
        return self._require(self.extra_table.viewport(), "Вьюпорт таблицы доп. расходов")

    @property
    def _extra_model(self) -> QAbstractItemModel:
        """Возвращает модель таблицы доп. расходов (см. ``_require``)."""
        return self._require(self.extra_table.model(), "Модель таблицы доп. расходов")

    @property
    def _smeta_model(self) -> QAbstractItemModel:
        """Возвращает модель таблицы сметы (см. ``_require``)."""
        return self._require(self.smeta_table.model(), "Модель таблицы сметы")

    @property
    def _split_model_ref(self) -> QAbstractItemModel:
        """Возвращает модель таблицы сплит-формы (см. ``_require``)."""
        return self._require(self.split_table.model(), "Модель таблицы сплит-формы")

    @staticmethod
    def _require(obj, what):
        """Возвращает ``obj``, сужая тип до не-None.

        В типах PyQt6 некоторые геттеры (``statusBar()``, ``menuBar()``,
        ``verticalHeader()``, ``horizontalHeader()``, ``item()``,
        ``selectionModel()``) объявлены как возвращающие ``Optional``.
        В рантайме они всегда возвращают объект, но статическому анализатору
        этого недостаточно. Этот helper выполняет сужение типа в одном месте,
        не загромождая код проверками ``if obj is None``.

        Args:
            obj: Любой объект, возможно ``None``.
            what (str): Название элемента — попадает в сообщение об ошибке.

        Returns:
            Тот же объект, но с типом, исключающим ``None``.

        Raises:
            RuntimeError: Если объект unexpectedly оказался ``None``.
        """
        if obj is None:
            raise RuntimeError(f"{what} недоступен")
        return obj

    def __init__(self):
        """Инициализирует состояние окна и собирает весь интерфейс.

        Порядок загрузки важен: сначала читаются настройки (папки базы и
        экспорта, коэффициент цен), затем открывается база данных, после чего
        создаются меню и вкладки, и в конце загружаются черновик сметы,
        ширины колонок и геометрия окна.
        """
        super().__init__()
        self.setWindowTitle(APP_TITLE)
        self.resize(*WINDOW_SIZE)

        # --- Состояние ---
        base_dir = _get_base_dir()
        self.db_folder = os.path.join(base_dir, "db")
        self.db_name = "smeta_db"
        self.export_folder = os.path.join(base_dir, "export")
        self.koeff_work = 1.0
        self.koeff_material = 1.0
        self.db_mgr = None

        # Настройки истории действий (Undo/Redo) и автосохранения черновика.
        # Загружаются из settings.json в _load_settings() ниже.
        self.undo_limit = UNDO_LIMIT_DEFAULT
        self.autosave_mode = AUTOSAVE_MODE_EVENTS
        self.autosave_interval_min = AUTOSAVE_INTERVAL_DEFAULT_MIN
        self.autosave_events = {key: True for key, _ in AUTOSAVE_EVENTS}

        # Данные сметы
        self.smeta_title = "Смета"
        self.smeta_rows = []
        self.extra_overhead1 = 0.0
        self.extra_overhead2 = 0.0
        self.extra_lifting1 = 0.0
        self.extra_lifting2 = 0.0
        self.extra_trash1 = 0.0
        self.extra_trash2 = 0.0
        self.extra_betonopump1 = 0.0
        self.extra_betonopump2 = 0.0
        self.sections = []
        self.works_combo_list = []

        # Признак того, что в ячейках сметы (нормы расхода / цены) были
        # локальные правки пользователя. Используется при пересчёте по кнопке
        # «Пересчитать»: если правки есть — пользователю предлагается выбор
        # между данными справочника и его собственными значениями.
        self._smeta_local_edits = False

        # Несохранённые изменения сметы (с момента последней выгрузки в файл).
        # При смене базы программа предлагает сохранить смету в файл.
        self._smeta_unsaved = False
        # Привязка сметы к базе и блокировка редактирования: старая смета
        # остаётся на экране, но добавление работ из справочника другой базы
        # и пересчёт по её нормам недоступны (см. _update_smeta_lock()).
        # Ключ заполняется после загрузки настроек и черновика: до этого
        # путь к активной базе ещё неизвестен (настройки читаются ниже).
        self._smeta_db_key = None
        self._smeta_locked = False

        # Черновик: состояние на момент запуска (для выхода без сохранения)
        self._skip_draft_save_on_close = False
        self._startup_draft_path = None
        self._startup_draft_snapshot = None  # байты файла черновика на старте (None — файла не было)

        # Undo-стек (ограниченный размер — настройка undo_limit)
        self._undo_stack = []
        self._redo_stack = []

        # Дебаунс автосохранения черновика: частые изменения не пишут файл
        # на каждый чих — запись выполняется не чаще, чем раз в _DRAFT_DEBOUNCE_MS.
        self._DRAFT_DEBOUNCE_MS = 800
        self._draft_timer = QTimer(self)
        self._draft_timer.setSingleShot(True)
        self._draft_timer.timeout.connect(self._save_draft_now)
        # Флаг «черновик изменён»: используется в режиме автосохранения по времени.
        self._draft_dirty = False
        # Таймер автосохранения по времени (каждые N минут).
        self._autosave_timer = QTimer(self)
        self._autosave_timer.timeout.connect(self._autosave_tick)

        # Копируемые значения
        self.copied_value = None
        self.copied_row = None

        # --- Настройки (загружаем до создания БД) ---
        self._settings_db_valid = False
        self._load_settings()
        self._apply_autosave_settings()

        # --- Если настройки отсутствуют или путь к БД недоступен — показываем диалог ---
        if not self._settings_db_valid:
            if not self._show_startup_db_dialog():
                sys.exit(0)

        # --- БД ---
        try:
            os.makedirs(self.db_folder, exist_ok=True)
            self.db_mgr = DatabaseManager(self.db_folder, self.db_name)
        except Exception as e:
            logger.error(f"Ошибка загрузки базы данных: {e}", exc_info=True)
            self.db_mgr = None
            QMessageBox.warning(
                self, "Ошибка загрузки базы данных",
                f"Не удалось загрузить базу данных:\n{e}\n\n"
                "Приложение продолжит работу без базы данных."
            )

        # --- Миграция локальных файлов в попользовательские (до чтения геометрии) ---
        self._migrate_local_files()

        # --- Предупреждение о сетевом расположении БД ---
        if self.db_mgr is not None and getattr(self.db_mgr, "is_network_db", False):
            QMessageBox.warning(
                self, "База данных на сетевом диске",
                "База данных расположена на сетевом ресурсе.\n\n"
                "Режим WAL отключён (журнал DELETE), чтобы избежать повреждения "
                "файла. При одновременной работе нескольких пользователей возможны "
                "задержки и конфликты записи.\n\n"
                "Рекомендуется хранить базу на локальном диске."
            )

        # --- Меню ---
        self._create_menu()

        # --- Загружаем геометрию окна ДО создания центрального виджета ---
        self._has_saved_geometry = self._load_window_geometry()

        # --- Центральный виджет ---
        central = QWidget()
        self.setCentralWidget(central)
        main_layout = QVBoxLayout(central)
        main_layout.setContentsMargins(8, 8, 8, 8)
        main_layout.setSpacing(6)

        # --- Табы ---
        self.tabs = QTabWidget()
        main_layout.addWidget(self.tabs)

        # --- Вкладка: Смета ---
        self._create_smeta_tab()
        self.tabs.addTab(self.smeta_tab, "Составление сметы")

        # --- Вкладка: Справочник ---
        self._create_reference_tab()
        self.tabs.addTab(self.ref_tab, "Справочник")

        # --- Статус-бар ---
        # statusBar() в типах PyQt6 возвращает Optional, поэтому сохраняем
        # стаб в атрибут: дальше он используется без проверок на None
        self._status = self._require(self.statusBar(), "Строка состояния")
        self._status.showMessage("Готово")

        # Индикатор общего доступа: ревизия БД и состояние обновления
        self.shared_db_label = QLabel()
        self.shared_db_label.setStyleSheet("QLabel { font-size: 12px; color: #555; }")
        self._status.addPermanentWidget(self.shared_db_label)

        # --- Кнопка выхода и дата/время ---
        btn_row = QHBoxLayout()
        btn_row.addStretch()
        
        self.koeff_label = QLabel()
        self.koeff_label.setAlignment(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
        self.koeff_label.setStyleSheet("QLabel { font-size: 12px; color: #555; }")
        btn_row.addWidget(self.koeff_label)

        self.datetime_label = QLabel()
        self.datetime_label.setFixedWidth(180)
        self.datetime_label.setAlignment(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
        self.datetime_label.setStyleSheet("QLabel { font-size: 12px; color: #555; }")
        btn_row.addWidget(self.datetime_label)
        
        btn_exit = QPushButton("🚪 Выход")
        btn_exit.setFixedHeight(24)
        btn_exit.setFixedWidth(80)
        btn_exit.setStyleSheet("QPushButton { text-align: center; }")
        btn_exit.clicked.connect(self._show_exit_dialog)
        btn_row.addWidget(btn_exit)
        
        bottom_widget = QWidget()
        bottom_widget.setLayout(btn_row)
        main_layout.addWidget(bottom_widget)

        # --- Горячие клавиши ---
        # Ctrl+Z и Ctrl+Y уже заданы в меню (_create_menu),
        # дублирующий QShortcut вызывал бы _undo/_redo дважды за нажатие.

        # --- Загружаем черновик ---
        self._load_draft()
        # Смета из черновика относится к базе, с которой запустились:
        # привязываем её к активной базе (иначе после смены базы и возврата
        # сравнение ключей не сходилось и блокировка не снималась).
        self._rebind_smeta_to_db()
        self._refresh_works_combo()
        self._load_column_widths()

        # --- Обновление даты/времени ---
        self._update_koeff_label()
        self._update_datetime()
        self.datetime_timer = self.startTimer(1000)

        # --- Индикатор общего доступа и опрос внешних изменений БД ---
        self._update_shared_indicator()
        self._DB_POLL_MS = 4000
        self._db_poll_timer = QTimer(self)
        self._db_poll_timer.setInterval(self._DB_POLL_MS)
        self._db_poll_timer.timeout.connect(self._poll_external_changes)
        self._db_poll_timer.start()

    # =======================================================================
    # Общий доступ к БД (несколько копий программы на одном файле)
    # =======================================================================
    def _update_shared_indicator(self):
        """Обновляет индикатор ревизии БД в строке состояния."""
        if self.db_mgr is None:
            self.shared_db_label.setText("БД: нет соединения")
            return
        self.shared_db_label.setText(f"БД: rev {self._db.rev}")

    def _poll_external_changes(self):
        """Периодически проверяет, не изменил ли БД другой экземпляр программы.

        Если ревизия выросла и локальных незаписанных изменений нет —
        перезагружает кэши и обновляет таблицы справочника. При наличии
        локальных изменений показывает предупреждение (обновление вручную
        по Ctrl+R, чтобы не потерять правки).
        """
        if self.db_mgr is None:
            return
        try:
            # Не вмешиваемся в фоновую загрузку сплит-формы.
            thread = getattr(self, "split_load_thread", None)
            if thread is not None and thread.isRunning():
                return
            if not self._db.check_external_changes():
                self._update_shared_indicator()
                return
            if self._db.has_local_changes():
                self.shared_db_label.setText("⚠ БД изменена извне (Ctrl+R)")
                return
            self._reload_from_db(notify=True)
        except Exception:
            logger.exception("Ошибка проверки внешних изменений БД")

    def _reload_from_db(self, notify: bool = False):
        """Перезагружает кэши из БД и обновляет таблицы справочника.

        Args:
            notify (bool): показать сообщение в строке состояния.
        """
        if self.db_mgr is None:
            return
        self._db.reload()
        self._refresh_reference_views()
        self._update_shared_indicator()
        if notify:
            self._status.showMessage(
                "Справочник обновлён: получены изменения из другой копии программы")

    def _refresh_reference_views(self):
        """Обновляет таблицы справочника и выпадающие списки из кэшей БД."""
        self._refresh_works_table()
        self._refresh_materials_table()
        self._refresh_link_works_combo()
        self._refresh_links_table()
        self._refresh_works_combo()
        self._refresh_split_view()

    def _manual_refresh_from_db(self):
        """Принудительно обновляет справочник из БД (Ctrl+R / меню «Файл»).

        Перед перезагрузкой сохраняет локальные изменения (flush), чтобы
        ручное обновление не приводило к потере правок.
        """
        if self.db_mgr is None:
            self._status.showMessage("Нет соединения с базой данных")
            return
        try:
            self._db.flush()
            self._reload_from_db(notify=False)
            self._status.showMessage("Справочник обновлён из базы")
        except Exception as e:
            logger.exception("Ошибка ручного обновления справочника")
            self._status.showMessage(f"Ошибка обновления: {e}")

    def timerEvent(self, a0):
        """Обновляет метку даты и времени каждую секунду.

        Имя параметра совпадает с базовым (``QObject.timerEvent``), иначе
        статический анализатор считает переопределение несовместимым.
        """
        if a0 is not None and a0.timerId() == self.datetime_timer:
            self._update_datetime()

    def _update_datetime(self):
        """Обновляет метку с текущими датой и временем."""
        now = datetime.now()
        self.datetime_label.setText(now.strftime("%d.%m.%Y %H:%M:%S"))

    def _update_koeff_label(self):
        """Обновляет метку с текущими коэффициентами цены из настроек."""
        self.koeff_label.setText(
            f"Кэф. В1 от В2: работы {self.koeff_work:g}, материалы {self.koeff_material:g}"
        )

    # ------------------------------------------------------------------
    # Пользовательские пути локальных файлов + однократная миграция
    # ------------------------------------------------------------------

    def _draft_path(self):
        return os.path.join(self.db_folder, f"smeta_draft_{_user_suffix()}.json")

    def _column_widths_path(self):
        return os.path.join(self.db_folder, f"column_widths_{_user_suffix()}.json")

    def _window_geometry_path(self):
        return os.path.join(self.db_folder, f"window_geometry_{_user_suffix()}.hex")

    def _migrate_local_files(self):
        """Переносит общие локальные файлы в попользовательские (однократно).

        Если в папке БД есть файл ``smeta_draft.json`` (без суффикса), а
        пользовательский не существует — переименовывает. То же для
        ``column_widths.json`` и ``window_geometry.hex``.
        """
        def _migrate(old_name, new_path):
            old_path = os.path.join(self.db_folder, old_name)
            if os.path.exists(old_path) and not os.path.exists(new_path):
                try:
                    os.rename(old_path, new_path)
                    logger.info("Миграция локального файла: %s → %s", old_name, new_path)
                except OSError:
                    logger.exception("Не удалось перенести локальный файл: %s", old_name)

        _migrate(DRAFT_FILE, self._draft_path())
        _migrate(COLUMN_WIDTHS_FILE, self._column_widths_path())
        _migrate("window_geometry.hex", self._window_geometry_path())

    # =======================================================================
    # Меню
    # =======================================================================
    def _create_menu(self):
        """Создаёт строку меню и связывает пункты с действиями окна.

        Формирует меню «Файл» (черновик, экспорт/импорт Excel, настройки,
        выход), «Правка» (отмена/повтор, добавление работы и раздела)
        и «Справка» (о программе). Горячие клавиши задаются прямо здесь.
        """
        menubar = self.menuBar()
        assert menubar is not None  # menuBar() объявлен как Optional, в рантайме всегда есть

        file_menu = QMenu("&Файл", self)
        menubar.addMenu(file_menu)

        act = QAction("🆕 &Новая смета", self)
        act.setShortcut(QKeySequence("Ctrl+N"))
        act.triggered.connect(self._new_smeta)
        file_menu.addAction(act)

        file_menu.addSeparator()

        act = QAction("💾 &Сохранить черновик", self)
        act.setShortcut(QKeySequence("Ctrl+S"))
        act.triggered.connect(self._save_draft_now)
        file_menu.addAction(act)

        act = QAction("📤 &Экспорт в Excel", self)
        act.setShortcut(QKeySequence("Ctrl+E"))
        act.triggered.connect(self._export_to_excel)
        file_menu.addAction(act)

        act = QAction("📥 &Импорт из Excel", self)
        act.setShortcut(QKeySequence("Ctrl+I"))
        act.triggered.connect(self._import_from_excel)
        file_menu.addAction(act)

        file_menu.addSeparator()

        act = QAction("🔄 Обновить из базы", self)
        act.setShortcut(QKeySequence("Ctrl+R"))
        act.triggered.connect(self._manual_refresh_from_db)
        file_menu.addAction(act)

        file_menu.addSeparator()

        act = QAction("⚙️ &Настройки", self)
        act.setShortcut(QKeySequence("Ctrl+,"))
        act.triggered.connect(self.show_settings)
        file_menu.addAction(act)

        file_menu.addSeparator()

        act = QAction("Вы&ход", self)
        act.setShortcut(QKeySequence("Ctrl+Q"))
        act.triggered.connect(self.close)
        file_menu.addAction(act)

        edit_menu = QMenu("&Правка", self)
        menubar.addMenu(edit_menu)

        act = QAction("&Отменить (Ctrl+Z)", self)
        act.setShortcut(QKeySequence.StandardKey.Undo)
        act.triggered.connect(self._undo)
        edit_menu.addAction(act)

        act = QAction("Повторить (Ctrl+Y)", self)
        act.setShortcut(QKeySequence("Ctrl+Y"))
        act.triggered.connect(self._redo)
        edit_menu.addAction(act)

        edit_menu.addSeparator()

        act = QAction("&Добавить работу", self)
        act.setShortcut(QKeySequence("Ctrl+W"))
        act.triggered.connect(self._add_work_row)
        edit_menu.addAction(act)

        act = QAction("Добавить &раздел", self)
        act.setShortcut(QKeySequence("Ctrl+D"))
        act.triggered.connect(self._show_section_dialog)
        edit_menu.addAction(act)

        help_menu = QMenu("&Справка", self)
        menubar.addMenu(help_menu)
        act = QAction("&О программе", self)
        act.setShortcut(QKeySequence.StandardKey.HelpContents)
        act.triggered.connect(self._show_about)
        help_menu.addAction(act)

    # =======================================================================
    # Вкладка «Смета»
    # =======================================================================
    def _create_smeta_tab(self):
        """Собирает вкладку «Составление сметы».

        Создаёт панель названия сметы и разделов, панель добавления работы
        (выпадающий список, объём, показ цен выбранной работы), саму таблицу
        сметы, панель доп. расходов и строку итогов. Результат сохраняется
        в атрибут self.smeta_tab.
        """
        self.smeta_tab = QWidget()
        layout = QVBoxLayout(self.smeta_tab)
        layout.setContentsMargins(4, 4, 4, 4)
        layout.setSpacing(4)

        # Верхняя панель
        top_row = QHBoxLayout()
        self.title_edit = QLineEdit()
        self.title_edit.setText(self.smeta_title)
        self.title_edit.setFixedWidth(750)
        self.title_edit.textChanged.connect(self._on_title_changed)
        top_row.addWidget(QLabel("Название сметы:"))
        top_row.addWidget(self.title_edit)
        top_row.addStretch()

        self.btn_new_smeta = QPushButton("🆕 Новая смета")
        self.btn_new_smeta.clicked.connect(self._new_smeta)
        top_row.addWidget(self.btn_new_smeta)

        self.btn_sections = QPushButton("📑 Разделы")
        self.btn_sections.clicked.connect(self._show_section_dialog)
        self.btn_sections.setFixedWidth(100)

        top_row.addWidget(self.btn_sections)
        layout.addLayout(top_row)

        # Панель добавления работы
        add_row = QHBoxLayout()
        self.work_combo = QComboBox()
        self.work_combo.setFixedWidth(650)
        self.work_combo.setEditable(True)
        self.work_combo.setInsertPolicy(QComboBox.InsertPolicy.NoInsert)
        self.work_combo.currentTextChanged.connect(self._on_work_combo_changed)

        btn_add = QPushButton("➕ Добавить")
        btn_add.clicked.connect(self._add_work_row)
        btn_add.setFixedWidth(110)
        self.btn_add_work = btn_add

        self.vol_spin = QDoubleSpinBox()
        self.vol_spin.setRange(0.001, 999999)
        self.vol_spin.setDecimals(3)
        self.vol_spin.setValue(1.0)
        self.vol_spin.setFixedWidth(100)

        self.price1_label = QLabel("0.00")
        self.price1_label.setFont(QFont(FONT_FAMILY, 10, QFont.Weight.Bold))
        self.price1_label.setFixedWidth(120)
        self.price1_label.setAlignment(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
        self.price1_label.setStyleSheet("color: #555; background: #f5f5f5; padding: 2px 4px; border-radius: 3px;")

        self.price2_label = QLabel("0.00")
        self.price2_label.setFont(QFont(FONT_FAMILY, 10, QFont.Weight.Bold))
        self.price2_label.setFixedWidth(120)
        self.price2_label.setAlignment(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
        self.price2_label.setStyleSheet("color: #555; background: #f5f5f5; padding: 2px 4px; border-radius: 3px;")

        add_row.addWidget(QLabel("Добавить работу:"))
        add_row.addWidget(self.work_combo)
        add_row.addWidget(btn_add)
        add_row.addWidget(QLabel("Объём:"))
        add_row.addWidget(self.vol_spin)
        add_row.addWidget(QLabel("Цена В1:"))
        add_row.addWidget(self.price1_label)
        add_row.addWidget(QLabel("Цена В2:"))
        add_row.addWidget(self.price2_label)
        layout.addLayout(add_row)

        # Плашка блокировки: показывается, когда смета относится к другой базе
        self.smeta_lock_banner = QLabel("⚠ База изменена, редактирование недоступно")
        self.smeta_lock_banner.setStyleSheet(
            "QLabel { background: #FFE1E1; color: #8B0000; border: 1px solid #C0504D;"
            " border-radius: 3px; padding: 4px 8px; font-weight: bold; }")
        self.smeta_lock_banner.setVisible(False)
        layout.addWidget(self.smeta_lock_banner)

        # Таблица сметы
        self.smeta_table = QTableWidget()
        self.smeta_table.setColumnCount(len(CALC_HEADERS))
        self.smeta_table.setHorizontalHeaderLabels(CALC_HEADERS)
        self.smeta_table.setRowCount(0)
        # verticalHeader()/horizontalHeader() в типах PyQt6 возвращают Optional,
        # поэтому заголовки сохраняются в атрибуты экземпляра
        self._smeta_vheader = self._require(self.smeta_table.verticalHeader(),
                                            "Вертикальный заголовок таблицы сметы")
        self._smeta_hheader = self._require(self.smeta_table.horizontalHeader(),
                                            "Горизонтальный заголовок таблицы сметы")
        self._smeta_vheader.setVisible(False)
        self.smeta_table.setAlternatingRowColors(True)
        self.smeta_table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.smeta_table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.smeta_table.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        self._smeta_vheader.setDefaultSectionSize(TABLE_ROW_HEIGHT)
        self._smeta_hheader.setSectionResizeMode(QHeaderView.ResizeMode.Interactive)
        self._smeta_hheader.setStretchLastSection(True)
        self.smeta_table.cellDoubleClicked.connect(self._on_cell_double_click)
        self.smeta_table.customContextMenuRequested.connect(self._show_table_context_menu)
        self._smeta_hheader.sectionResized.connect(self._save_column_widths)
        layout.addWidget(self.smeta_table, 1)  # stretch=1 — растягивается только таблица сметы

        # Итоги
        totals_widget = QWidget()
        totals_layout = QHBoxLayout(totals_widget)
        self.lbl_total1 = QLabel("Итого В1: 0.00 руб.")
        self.lbl_total1.setFont(QFont(FONT_FAMILY, 11, QFont.Weight.Bold))
        self.lbl_total2 = QLabel("Итого В2: 0.00 руб.")
        self.lbl_total2.setFont(QFont(FONT_FAMILY, 11, QFont.Weight.Bold))
        self.lbl_savings = QLabel("Экономия: 0.00 руб. (0.0%)")
        self.lbl_savings.setFont(QFont(FONT_FAMILY, 10))
        totals_layout.addWidget(self.lbl_total1)
        totals_layout.addWidget(self.lbl_total2)
        totals_layout.addWidget(self.lbl_savings)
        totals_layout.addStretch()
        layout.addWidget(totals_widget)

        # Доп. расходы — таблица
        exp_widget = QWidget()
        exp_layout = QVBoxLayout(exp_widget)

        self.extra_table = QTableWidget()
        self.extra_table.setColumnCount(3)
        self.extra_table.setHorizontalHeaderLabels(["Дополнительные затраты", "Стоимость В1", "Стоимость В2"])
        self.extra_table.setRowCount(4)
        self.extra_table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self._extra_vheader = self._require(self.extra_table.verticalHeader(),
                                            "Вертикальный заголовок доп. расходов")
        self._extra_hheader = self._require(self.extra_table.horizontalHeader(),
                                            "Горизонтальный заголовок доп. расходов")
        self._extra_vheader.setVisible(False)
        self._extra_vheader.setDefaultSectionSize(TABLE_ROW_HEIGHT)
        self._extra_hheader.setSectionResizeMode(QHeaderView.ResizeMode.Interactive)
        self._extra_hheader.setStretchLastSection(True)
        self._extra_hheader.sectionResized.connect(self._save_column_widths)
        self.extra_table.cellDoubleClicked.connect(self._on_extra_cell_double_click)

        row_labels = [
            "Накладные и транспортные расходы",
            "Подъёмные механизмы",
            "Вывоз мусора",
            "Бетононасос",
        ]
        for r, label in enumerate(row_labels):
            self.extra_table.setItem(r, 0, QTableWidgetItem(label))
            _item(self.extra_table, r, 0).setTextAlignment(Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter)
            _item(self.extra_table, r, 0).setFlags(_item(self.extra_table, r, 0).flags() & ~Qt.ItemFlag.ItemIsEditable)
            self.extra_table.setItem(r, 1, _cell("0.00", True))
            self.extra_table.setItem(r, 2, _cell("0.00", True))

        # Сигнал подключаем ПОСЛЕ заполнения строк: иначе каждый программный
        # setItem при инициализации вызывает _on_extra_table_changed → лишние
        # push_undo + пересборка сметы (8 шт.) на каждый запуск приложения.
        self.extra_table.cellChanged.connect(self._on_extra_table_changed)
        # Фиксированная высота: 4 строки + шапка
        self.extra_table.setFixedHeight(4 * TABLE_ROW_HEIGHT + 32)
        exp_layout.addWidget(self.extra_table)
        layout.addWidget(exp_widget)

        # Кнопки
        btn_row = QHBoxLayout()
        btn_save = QPushButton("💾 Сохранить"); btn_save.clicked.connect(self._save_draft_now)
        btn_export = QPushButton("📤 Экспорт Excel"); btn_export.clicked.connect(self._export_to_excel)
        btn_import = QPushButton("📥 Импорт Excel"); btn_import.clicked.connect(self._import_from_excel)
        btn_recalc = QPushButton("🔄 Пересчитать"); btn_recalc.clicked.connect(self._recalc_smeta)
        self.btn_recalc = btn_recalc
        btn_clear = QPushButton("🗑 Очистить смету"); btn_clear.clicked.connect(self._clear_smeta)
        btn_settings = QPushButton("⚙️ Настройки")
        btn_settings.clicked.connect(self.show_settings)

        btn_row.addWidget(btn_save)
        btn_row.addWidget(btn_export)
        btn_row.addWidget(btn_import)
        btn_row.addWidget(btn_recalc)
        btn_row.addStretch()
        btn_row.addWidget(btn_settings)
        btn_row.addWidget(btn_clear)
        layout.addLayout(btn_row)

        # Сигналы — для extra_table уже подключён cellChanged

    # =======================================================================
    # Вкладка «Справочник»
    # =======================================================================
    def _create_reference_tab(self):
        """Собирает вкладку «Справочник».

        Создаёт панель выбора базы данных (список .db-файлов, создание,
        открытие, обновление) и вложенные вкладки «Работы», «Материалы»,
        «Связи». Результат сохраняется в атрибут self.ref_tab.
        """
        self.ref_tab = QWidget()
        layout = QVBoxLayout(self.ref_tab)
        layout.setContentsMargins(4, 4, 4, 4)
        layout.setSpacing(4)

        # --- Панель выбора базы данных ---
        db_row = QHBoxLayout()
        db_row.addWidget(QLabel("📁 База данных:"))

        self.db_combo = QComboBox()
        self.db_combo.setFixedWidth(300)
        self.db_combo.currentTextChanged.connect(self._on_db_selected)
        db_row.addWidget(self.db_combo)

        self.btn_new_db = QPushButton("➕ Новая база")
        self.btn_new_db.clicked.connect(self._show_new_database_dialog)
        db_row.addWidget(self.btn_new_db)

        self.btn_open_db = QPushButton("📂 Открыть базу...")
        self.btn_open_db.clicked.connect(self._open_existing_db)
        db_row.addWidget(self.btn_open_db)

        self.btn_refresh_dbs = QPushButton("🔄 Обновить")
        self.btn_refresh_dbs.clicked.connect(self._refresh_db_list)
        db_row.addWidget(self.btn_refresh_dbs)

        db_row.addStretch()
        layout.addLayout(db_row)

        self.ref_tabs = QTabWidget()
        layout.addWidget(self.ref_tabs)

        self._create_works_table_tab()
        self.ref_tabs.addTab(self.works_tab, "Работы")

        self._create_materials_table_tab()
        self.ref_tabs.addTab(self.materials_tab, "Материалы")

        self._create_links_tab()
        self.ref_tabs.addTab(self.links_tab, "Связи")

        self._create_split_prices_tab()
        self.ref_tabs.addTab(self.split_tab, "Сплит-форма (цены)")

        self._refresh_db_list()

    # =======================================================================
    # Выбор базы данных
    # =======================================================================
    def _refresh_db_list(self):
        """Заполняет выпадающий список базами данных (.db) из папки базы."""
        self.db_combo.blockSignals(True)
        try:
            names = sorted(
                os.path.splitext(f)[0]
                for f in os.listdir(self.db_folder)
                if f.lower().endswith(".db")
            )
            # Активная база всегда присутствует в списке, даже если лежит в другой папке
            if self.db_name not in names:
                names.insert(0, self.db_name)
            self.db_combo.clear()
            self.db_combo.addItems(names)
            self.db_combo.setCurrentText(self.db_name)
        except Exception:
            logger.exception("Не удалось обновить список баз данных")
        finally:
            self.db_combo.blockSignals(False)

    def _on_db_selected(self, name):
        """Переключается на базу, выбранную в выпадающем списке."""
        name = (name or "").strip()
        if not name or name == self.db_name:
            return
        self._switch_database(self.db_folder, name)

    def _open_existing_db(self):
        """Открывает существующую базу данных через диалог выбора файла."""
        path, _ = QFileDialog.getOpenFileName(
            self, "Выберите файл базы данных", self.db_folder, "База данных (*.db);;Все файлы (*)"
        )
        if not path:
            return
        folder, filename = os.path.split(path)
        name = os.path.splitext(filename)[0]
        if not name:
            return
        self._switch_database(folder, name)

    def _switch_database(self, folder, name):
        """Переключает приложение на указанную базу данных.

        Закрывает текущую базу (с сохранением), создаёт новый
        DatabaseManager и обновляет все таблицы и списки.

        Args:
            folder (str): папка с файлом базы данных.
            name (str): имя базы (без расширения).
        """
        try:
            if self._autosave_event_enabled("import_switch"):
                self._save_draft_now()
        except Exception:
            logger.exception("Ошибка сохранения черновика при переключении базы")

        # Несохранённые изменения сметы: предлагаем выгрузить файл до смены
        # базы (иначе после переключения смета будет заблокирована).
        if not self._confirm_save_before_switch():
            return

        # Новый менеджер создаём ДО закрытия старого: если конструктор упадёт,
        # self.db_mgr остаётся рабочим соединением с прежней базой (раньше
        # старый менеджер уже был закрыт, и приложение ломалось при следующем
        # обращении к БД).
        try:
            new_mgr = DatabaseManager(folder, name)
        except Exception as e:
            QMessageBox.critical(self, "Ошибка", f"Не удалось открыть базу данных:\n{e}")
            return

        if self.db_mgr is not None:
            try:
                self._db.flush()
            except Exception:
                logger.exception("Ошибка сохранения текущей БД при переключении")
            try:
                self._db.close()
            except Exception:
                logger.exception("Ошибка закрытия текущей БД при переключении")

        self.db_mgr = new_mgr
        self.db_folder = folder
        self.db_name = name  # присваиваем только после успешного открытия
        # Переносим локальные файлы новой папки БД в попользовательские и
        # обновляем снимок черновика для новой базы.
        self._migrate_local_files()
        self._refresh_startup_draft_snapshot()
        self._save_settings()
        self._refresh_db_list()
        # Сбрасываем поля поиска, чтобы новая база не отображалась
        # с фильтром, оставшимся от предыдущей.
        self.works_filter_edit.clear()
        self.materials_filter_edit.clear()
        self.split_filter_edit.clear()
        self._refresh_works_table()
        self._refresh_materials_table()
        self._refresh_link_works_combo()
        self._refresh_links_table()
        self._refresh_works_combo()
        self._refresh_split_view()
        # Смета относится к прежнему справочнику: блокируем редактирование,
        # чтобы нормы одной базы не смешивались с ценами другой.
        self._update_smeta_lock()
        self._status.showMessage(f"Активная база: {os.path.join(folder, name + '.db')}")
        if getattr(new_mgr, "is_network_db", False):
            QMessageBox.warning(
                self, "База данных на сетевом диске",
                "Выбранная база данных расположена на сетевом ресурсе.\n"
                "Режим WAL отключён; при одновременной работе возможны задержки."
            )

    def _create_works_table_tab(self):
        """Собирает вкладку «Работы» справочника.

        Создаёт поле поиска, таблицу работ (№, название, единица измерения,
        цены вариантов В1/В2) и форму с кнопками добавления, обновления и
        удаления работы. Таблица заполняется вызовом _refresh_works_table().
        """
        self.works_tab = QWidget()
        layout = QVBoxLayout(self.works_tab)
        layout.setContentsMargins(4, 4, 4, 4)
        layout.setSpacing(4)

        filter_row = QHBoxLayout()
        self.works_filter_edit = QLineEdit()
        self.works_filter_edit.setPlaceholderText("Поиск...")
        self.works_filter_edit.setFixedWidth(300)
        self.works_filter_edit.textChanged.connect(self._filter_works)
        filter_row.addWidget(QLabel("Поиск:"))
        filter_row.addWidget(self.works_filter_edit)
        filter_row.addStretch()
        layout.addLayout(filter_row)

        self.works_table = QTableWidget()
        self.works_table.setColumnCount(5)
        self.works_table.setHorizontalHeaderLabels(["№", "Название", "Ед. изм.", "Цена В1", "Цена В2"])
        self.works_table.setEditTriggers(QAbstractItemView.EditTrigger.DoubleClicked)
        self.works_table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self._works_vheader = self._require(self.works_table.verticalHeader(),
                                            "Вертикальный заголовок таблицы работ")
        self._works_hheader = self._require(self.works_table.horizontalHeader(),
                                            "Горизонтальный заголовок таблицы работ")
        self._works_vheader.setVisible(False)
        self._works_vheader.setDefaultSectionSize(TABLE_ROW_HEIGHT)
        self._works_hheader.setSectionResizeMode(QHeaderView.ResizeMode.Interactive)
        self._works_hheader.setStretchLastSection(True)
        self._works_hheader.sectionResized.connect(self._save_column_widths)
        self.works_table.cellDoubleClicked.connect(self._on_works_double_click)
        self.works_table.itemChanged.connect(self._on_work_item_changed)
        layout.addWidget(self.works_table)

        form = QFormLayout()
        self.ref_work_name = QLineEdit()
        self.ref_work_unit = QLineEdit()
        self.ref_work_price1 = QDoubleSpinBox(); self.ref_work_price1.setRange(0, 99999999); self.ref_work_price1.setDecimals(2)
        self.ref_work_price2 = QDoubleSpinBox(); self.ref_work_price2.setRange(0, 99999999); self.ref_work_price2.setDecimals(2)
        form.addRow("Название:", self.ref_work_name)
        form.addRow("Ед. изм.:", self.ref_work_unit)
        form.addRow("Цена В1:", self.ref_work_price1)
        form.addRow("Цена В2:", self.ref_work_price2)
        layout.addLayout(form)

        btn_row = QHBoxLayout()
        self.btn_add_work = QPushButton("➕ Добавить"); self.btn_add_work.clicked.connect(self._add_work)
        self.btn_update_work = QPushButton("✏️ Обновить"); self.btn_update_work.clicked.connect(self._update_work)
        self.btn_delete_work = QPushButton("🗑 Удалить"); self.btn_delete_work.clicked.connect(self._delete_work)
        btn_row.addWidget(self.btn_add_work)
        btn_row.addWidget(self.btn_update_work)
        btn_row.addWidget(self.btn_delete_work)
        btn_row.addStretch()
        layout.addLayout(btn_row)

        self._refresh_works_table()

    def _create_materials_table_tab(self):
        """Собирает вкладку «Материалы» справочника.

        Создаёт поле поиска, таблицу материалов (№, название, единица
        измерения, цены вариантов В1/В2) и форму с кнопками добавления,
        обновления и удаления материала. Таблица заполняется вызовом
        _refresh_materials_table().
        """
        self.materials_tab = QWidget()
        layout = QVBoxLayout(self.materials_tab)
        layout.setContentsMargins(4, 4, 4, 4)
        layout.setSpacing(4)

        filter_row = QHBoxLayout()
        self.materials_filter_edit = QLineEdit()
        self.materials_filter_edit.setPlaceholderText("Поиск...")
        self.materials_filter_edit.setFixedWidth(300)
        self.materials_filter_edit.textChanged.connect(self._filter_materials)
        filter_row.addWidget(QLabel("Поиск:"))
        filter_row.addWidget(self.materials_filter_edit)
        filter_row.addStretch()
        layout.addLayout(filter_row)

        self.materials_table = QTableWidget()
        self.materials_table.setColumnCount(5)
        self.materials_table.setHorizontalHeaderLabels(["№", "Название", "Ед. изм.", "Цена В1", "Цена В2"])
        self.materials_table.setEditTriggers(QAbstractItemView.EditTrigger.DoubleClicked)
        self.materials_table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self._materials_vheader = self._require(self.materials_table.verticalHeader(),
                                                "Вертикальный заголовок таблицы материалов")
        self._materials_hheader = self._require(self.materials_table.horizontalHeader(),
                                                "Горизонтальный заголовок таблицы материалов")
        self._materials_vheader.setVisible(False)
        self._materials_vheader.setDefaultSectionSize(TABLE_ROW_HEIGHT)
        self._materials_hheader.setSectionResizeMode(QHeaderView.ResizeMode.Interactive)
        self._materials_hheader.setStretchLastSection(True)
        self._materials_hheader.sectionResized.connect(self._save_column_widths)
        self.materials_table.cellDoubleClicked.connect(self._on_materials_double_click)
        self.materials_table.itemChanged.connect(self._on_material_item_changed)
        layout.addWidget(self.materials_table)

        form = QFormLayout()
        self.ref_mat_name = QLineEdit()
        self.ref_mat_unit = QLineEdit()
        self.ref_mat_price1 = QDoubleSpinBox(); self.ref_mat_price1.setRange(0, 99999999); self.ref_mat_price1.setDecimals(2)
        self.ref_mat_price2 = QDoubleSpinBox(); self.ref_mat_price2.setRange(0, 99999999); self.ref_mat_price2.setDecimals(2)
        form.addRow("Название:", self.ref_mat_name)
        form.addRow("Ед. изм.:", self.ref_mat_unit)
        form.addRow("Цена В1:", self.ref_mat_price1)
        form.addRow("Цена В2:", self.ref_mat_price2)
        layout.addLayout(form)

        btn_row = QHBoxLayout()
        self.btn_add_mat = QPushButton("➕ Добавить"); self.btn_add_mat.clicked.connect(self._add_material)
        self.btn_update_mat = QPushButton("✏️ Обновить"); self.btn_update_mat.clicked.connect(self._update_material)
        self.btn_delete_mat = QPushButton("🗑 Удалить"); self.btn_delete_mat.clicked.connect(self._delete_material)
        btn_row.addWidget(self.btn_add_mat)
        btn_row.addWidget(self.btn_update_mat)
        btn_row.addWidget(self.btn_delete_mat)
        btn_row.addStretch()
        layout.addLayout(btn_row)

        self._refresh_materials_table()

    def _create_links_tab(self):
        """Собирает вкладку «Связи» справочника.

        Создаёт выпадающий список работ, таблицу закреплённых за выбранной
        работой материалов (материал, единица измерения, нормы расхода и цены
        вариантов В1/В2, признак округления) и кнопки добавления/удаления
        связи. Список работ заполняется _refresh_link_works_combo().
        """
        self.links_tab = QWidget()
        layout = QVBoxLayout(self.links_tab)
        layout.setContentsMargins(4, 4, 4, 4)
        layout.setSpacing(4)

        combo_row = QHBoxLayout()
        self.link_work_combo = QComboBox()
        self.link_work_combo.setEditable(True)
        self.link_work_combo.setFixedWidth(700)
        self.link_work_combo.currentTextChanged.connect(self._refresh_links_table)
        self.link_work_combo.currentTextChanged.connect(self._update_link_work_unit)
        combo_row.addWidget(QLabel("Работа:"))
        combo_row.addWidget(self.link_work_combo)

        # Нередактируемое поле с единицей измерения выбранной работы
        self.link_work_unit_label = QLabel("—")
        self.link_work_unit_label.setMinimumWidth(90)
        self.link_work_unit_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.link_work_unit_label.setStyleSheet(
            "color: #555; background: #f5f5f5; padding: 2px 6px; border-radius: 3px;"
        )
        combo_row.addWidget(QLabel("Ед. изм.:"))
        combo_row.addWidget(self.link_work_unit_label)

        combo_row.addStretch()
        layout.addLayout(combo_row)

        self.links_table = QTableWidget()
        self.links_table.setColumnCount(7)
        self.links_table.setHorizontalHeaderLabels(["Материал", "Ед. изм.", "Расход В1", "Расход В2", "Цена В1", "Цена В2", "Окр. ↑"])
        self.links_table.setEditTriggers(QAbstractItemView.EditTrigger.DoubleClicked)
        self.links_table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self._links_vheader = self._require(self.links_table.verticalHeader(),
                                            "Вертикальный заголовок таблицы связей")
        self._links_hheader = self._require(self.links_table.horizontalHeader(),
                                            "Горизонтальный заголовок таблицы связей")
        self._links_vheader.setVisible(False)
        self._links_vheader.setDefaultSectionSize(TABLE_ROW_HEIGHT)
        self._links_hheader.setSectionResizeMode(QHeaderView.ResizeMode.Interactive)
        self._links_hheader.setStretchLastSection(True)
        self._links_hheader.sectionResized.connect(self._save_column_widths)
        self.links_table.itemChanged.connect(self._on_link_item_changed)
        layout.addWidget(self.links_table)

        btn_row = QHBoxLayout()
        self.btn_add_link = QPushButton("➕ Добавить связь"); self.btn_add_link.clicked.connect(self._add_link)
        self.btn_remove_link = QPushButton("🗑 Удалить связь"); self.btn_remove_link.clicked.connect(self._remove_link)
        btn_row.addWidget(self.btn_add_link)
        btn_row.addWidget(self.btn_remove_link)
        btn_row.addStretch()
        layout.addLayout(btn_row)

        self._refresh_link_works_combo()

    # ===========================================================================
    # Вкладка «Сплит-форма (цены)»
    # ===========================================================================
    def _create_split_prices_tab(self):
        """Собирает вкладку «Сплит-форма (цены)» справочника.

        Создаёт таблицу QTableView с моделью SplitPriceTableModel,
        поля поиска и фильтра по типу, кнопки управления.
        """
        self.split_tab = QWidget()
        layout = QVBoxLayout(self.split_tab)
        layout.setContentsMargins(4, 4, 4, 4)
        layout.setSpacing(4)

        # Панель управления
        ctrl = QHBoxLayout()

        # Фильтр по типу
        self.split_kind_combo = QComboBox()
        self.split_kind_combo.addItems(["Все", KIND_MATERIAL, KIND_MACHINE])
        self.split_kind_combo.currentTextChanged.connect(self._refresh_split_view)
        ctrl.addWidget(QLabel("Тип:"))
        ctrl.addWidget(self.split_kind_combo)

        # Поиск
        self.split_filter_edit = QLineEdit()
        self.split_filter_edit.setPlaceholderText("Поиск по названию, коду, группе...")
        self.split_filter_edit.setFixedWidth(350)
        ctrl.addWidget(QLabel("Поиск:"))
        ctrl.addWidget(self.split_filter_edit)
        ctrl.addStretch()

        # Задержка применения поиска — 47k строк фильтровать на каждое нажатие затратно
        self._split_filter_timer = QTimer(self)
        self._split_filter_timer.setSingleShot(True)
        self._split_filter_timer.setInterval(350)
        self._split_filter_timer.timeout.connect(self._refresh_split_view)
        self.split_filter_edit.textChanged.connect(self._split_filter_timer.start)

        self.split_count_label = QLabel("Записей: 0")
        self.split_count_label.setStyleSheet("color: #555;")
        ctrl.addWidget(self.split_count_label)
        layout.addLayout(ctrl)

        # Таблица с сортировкой по клику на заголовок
        self.split_table = QTableView()
        self._split_model = SplitPriceTableModel()
        self.split_table.setModel(self._split_model)
        self.split_table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.split_table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.split_table.setWordWrap(False)
        self._split_vheader = self._require(self.split_table.verticalHeader(),
                                            "Вертикальный заголовок сплит-формы")
        self._split_hheader = self._require(self.split_table.horizontalHeader(),
                                            "Горизонтальный заголовок сплит-формы")
        self._split_vheader.setVisible(False)
        self._split_vheader.setDefaultSectionSize(TABLE_ROW_HEIGHT)
        self._split_hheader.setSectionResizeMode(QHeaderView.ResizeMode.Interactive)
        self._split_hheader.setStretchLastSection(True)
        self.split_table.setAlternatingRowColors(True)
        # Сортировка по нажатию на заголовок (повторный клик — обратный порядок).
        # Обработка — в SplitPriceTableModel.sort(): сортировка DataFrame
        # вместо QSortFilterProxyModel, который на 47k строк сравнивает ячейки
        # через data() и сортирует десятки секунд.
        self.split_table.setSortingEnabled(True)
        # Начальное состояние — без сортировки (порядок файла), иначе Qt
        # ставит индикатор на первой колонке и подсвечивает её без причины.
        # setSortingEnabled(True) может успеть вызвать sort(0) — поэтому
        # дополнительно явно сбрасываем сортировку самой модели.
        self._split_hheader.setSortIndicator(-1, Qt.SortOrder.AscendingOrder)
        self._split_model.clear_sort()
        # Ширины колонок: значения по умолчанию, далее их перезапишет _load_column_widths
        for c, w in enumerate(SPLIT_DEFAULT_WIDTHS):
            self.split_table.setColumnWidth(c, w)
        self._split_hheader.sectionResized.connect(self._save_column_widths)
        layout.addWidget(self.split_table)

        # Прогресс загрузки
        prog_row = QHBoxLayout()
        self.split_progress = QProgressBar()
        self.split_progress.setFixedHeight(20)
        self.split_progress.setVisible(False)
        prog_row.addWidget(self.split_progress, 1)
        self.split_cancel_btn = QPushButton("✖ Отмена")
        self.split_cancel_btn.setFixedWidth(90)
        self.split_cancel_btn.setVisible(False)
        self.split_cancel_btn.clicked.connect(self._cancel_split_load)
        prog_row.addWidget(self.split_cancel_btn)
        layout.addLayout(prog_row)

        # Кнопки
        btn_row = QHBoxLayout()
        btn_download = QPushButton("🌐 Скачать сплит-форму с сайта ФГИС ЦС"); btn_download.clicked.connect(self._open_fgis_website)
        btn_load = QPushButton("📥 Загрузить сплит-форму"); btn_load.clicked.connect(self._load_split_form)
        btn_export = QPushButton("📤 Выгрузить в Excel"); btn_export.clicked.connect(self._export_split_prices)
        btn_clear = QPushButton("🗑 Очистить"); btn_clear.clicked.connect(self._clear_split_prices)
        btn_transfer = QPushButton("➡️ Перенести в справочник"); btn_transfer.clicked.connect(self._transfer_split_to_materials)
        btn_row.addWidget(btn_download)
        btn_row.addWidget(btn_load)
        btn_row.addWidget(btn_export)
        btn_row.addWidget(btn_clear)
        btn_row.addStretch()
        btn_row.addWidget(btn_transfer)
        layout.addLayout(btn_row)

        # Поток загрузки
        self.split_load_thread = None

        # Первоначальное заполнение данными из текущей базы
        self._refresh_split_view()

    def _refresh_split_view(self):
        """Перезаполняет таблицу сплит-формы отфильтрованными данными.

        Сортировка по колонке сохраняется, ширины колонок не меняются —
        они задаются один раз (или восстанавливаются из column_widths.json).
        """
        query = self.split_filter_edit.text().strip()
        kind = self.split_kind_combo.currentText().strip()
        kind = kind if kind != "Все" else ""

        df = self._db.search_split_prices(query, kind)
        self._split_model.set_data(df)
        self.split_count_label.setText(f"Записей: {df.shape[0]}")

    def _open_fgis_website(self):
        """Открывает раздел «Сметные цены и индексы» сайта ФГИС ЦС в браузере.

        На странице необходимо выбрать субъект РФ, ценовую зону и квартал,
        после чего скачать файл сплит-формы кнопкой «Скачать сплит-форму».
        """
        QDesktopServices.openUrl(QUrl("https://fgiscs.minstroyrf.ru/prices"))
        self._status.showMessage(
            "Открыт сайт ФГИС ЦС. Выберите регион и квартал, скачайте сплит-форму, "
            "затем загрузите файл кнопкой «Загрузить сплит-форму»."
        )

    def _load_split_form(self):
        """Открывает диалог выбора файла и запускает загрузку в отдельном потоке."""
        if self.split_load_thread is not None and self.split_load_thread.isRunning():
            QMessageBox.warning(self, "Ошибка", "Загрузка уже выполняется.")
            return

        path, _ = QFileDialog.getOpenFileName(
            self, "Выберите файл сплит-формы", self.export_folder, "Excel (*.xlsx)"
        )
        if not path:
            return

        self.split_progress.setVisible(True)
        self.split_cancel_btn.setVisible(True)
        self.split_progress.setRange(0, 0)  # индикатор ожидания до первой пачки строк
        self._status.showMessage("Загрузка сплит-формы...")

        self.split_load_thread = SplitFormLoadThread(path)
        self.split_load_thread.progress.connect(self._on_split_load_progress)
        self.split_load_thread.ready.connect(self._on_split_load_ready)
        self.split_load_thread.error.connect(self._on_split_load_error)
        self.split_load_thread.finished.connect(self._on_split_load_finished)
        self.split_load_thread.start()

    def _cancel_split_load(self):
        """Запрашивает отмену идущей загрузки сплит-формы."""
        if self.split_load_thread is not None and self.split_load_thread.isRunning():
            self.split_load_thread.cancel()
            self.split_cancel_btn.setEnabled(False)
            self._status.showMessage("Отмена загрузки...")

    def _on_split_load_progress(self, processed, total):
        """Обновляет прогресс-бар при чтении сплит-формы."""
        if self.split_progress.maximum() == 0:
            self.split_progress.setRange(0, max(total, 1))
        self.split_progress.setValue(processed)
        self._status.showMessage(f"Загрузка: {processed:,} из {total:,} строк")

    def _on_split_load_ready(self, records, stats):
        """Обрабатывает успешное завершение загрузки сплит-формы."""
        if stats.get('cancelled'):
            self._status.showMessage("Загрузка отменена — данные не изменены")
            return

        # Показываем пользователю, что происходит (на флешке commit может занять 7-8 сек)
        self._status.showMessage("Сохранение в базу...")
        QApplication.processEvents()

        # Инкрементальное обновление: добавление новых, обновление изменённых,
        # удаление отсутствующих в файле. Значительно быстрее полной замены
        # для больших справочников (47k+ строк).
        inc_stats = self._db.update_split_prices_incremental(records)
        self._db.save_split_prices_now()

        self._refresh_split_view()
        msg = (f"Загружено записей: {stats['imported']:,}\n"
               f"Пропущено тарифов на перевозку: {stats['transport']:,}\n"
               f"Пропущено оплаты труда: {stats['labor']:,}\n"
               f"Без цены (прочерки): {stats['no_price']:,}\n\n"
               f"Обновлено: {inc_stats['updated']}\n"
               f"Добавлено: {inc_stats['added']}\n"
               f"Удалено: {inc_stats['removed']}")
        self._status.showMessage(
            f"Сплит-форма: {stats['imported']:,} записей с НДС 22%"
        )
        QMessageBox.information(self, "Загрузка завершена", msg)

    def _on_split_load_error(self, error_msg):
        """Обработка ошибки при загрузке сплит-формы."""
        self._status.showMessage(f"Ошибка загрузки: {error_msg}")
        QMessageBox.critical(self, "Ошибка загрузки", f"Не удалось загрузить файл:\n{error_msg}")

    def _on_split_load_finished(self):
        """Завершает загрузку: скрывает прогресс и кнопку отмены."""
        self.split_progress.setVisible(False)
        self.split_cancel_btn.setVisible(False)
        self.split_cancel_btn.setEnabled(True)
        self.split_load_thread = None

    def _export_split_prices(self):
        """Выгружает справочник цен из сплит-формы в Excel."""
        df = self._db.get_split_prices()
        if df.empty:
            QMessageBox.warning(self, "Ошибка", "Справочник цен пуст. Сначала загрузите сплит-форму.")
            return

        path, _ = QFileDialog.getSaveFileName(
            self, "Сохранить справочник цен", self.export_folder, "Excel (*.xlsx)"
        )
        if not path:
            return
        if not path.lower().endswith('.xlsx'):
            path += '.xlsx'

        try:
            export_split_prices_to_excel(df, path)
            self._status.showMessage(f"Выгрузка: {path}")
            QMessageBox.information(self, "Выгрузка", f"Справочник сохранён:\n{path}")
        except Exception as e:
            QMessageBox.critical(self, "Ошибка выгрузки", str(e))

    def _clear_split_prices(self):
        """Очищает справочник цен из сплит-формы."""
        reply = QMessageBox.question(
            self, "Подтверждение",
            "Очистить весь справочник цен сплит-формы?",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            QMessageBox.StandardButton.No
        )
        if reply != QMessageBox.StandardButton.Yes:
            return
        self._db.clear_split_prices()
        self._db.save_split_prices_now()
        self._refresh_split_view()
        self._status.showMessage("Справочник цен очищен")

    def _split_record_at(self, view_row: int):
        """Возвращает запись таблицы сплит-формы по номеру строки в представлении.

        Сортировка выполняется внутри модели, поэтому номер строки в QTableView
        совпадает с номером строки модели.

        Args:
            view_row (int): номер строки в представлении (видимая сортировка).

        Returns:
            dict | None: запись или None, если строка вне диапазона.
        """
        return self._split_model.record_at(view_row)

    def _transfer_split_to_materials(self):
        """Переносит выделенные позиции из сплит-формы в справочник материалов.

        Для каждой выделенной строки создаёт или обновляет материал:
        name, unit из сплит-формы; price_2 = price_vat (с НДС 22%),
        price_1 = price_2 * koeff_material (коэффициент для материалов из настроек).
        """
        sel = self._split_table_selection.selectedRows()
        if not sel:
            QMessageBox.warning(self, "Ошибка", "Выделите строки для переноса.")
            return

        items = []
        for row_index in sel:
            rec = self._split_record_at(row_index.row())
            if rec is None:
                continue
            name = str(rec['name']).strip()
            if not name:
                continue
            price_vat = float(rec['price_vat'] or 0.0)
            items.append({
                'name': name,
                'unit': str(rec['unit']).strip(),
                'price_1': round(price_vat * self.koeff_material, 2),
                'price_2': price_vat,
            })

        if not items:
            QMessageBox.warning(self, "Ошибка", "В выделении нет корректных записей.")
            return

        added, updated = self._db.upsert_materials_bulk(items)
        self._db.flush()
        self._refresh_materials_table()
        self._status.showMessage(f"Перенесено: добавлено {added}, обновлено {updated}")
        QMessageBox.information(self, "Перенос завершён",
                                f"Добавлено материалов: {added}\n"
                                f"Обновлено материалов: {updated}")

    def _refresh_works_table(self):
        """Перезаполняет таблицу работ данными из текущей базы.

        Сигналы таблицы на время заполнения отключаются, чтобы программная
        установка ячеек не вызвала сохранение изменений в БД.
        """
        self.works_table.blockSignals(True)
        df = self._db.get_works()
        self.works_table.setRowCount(len(df))
        # i — позиция строки таблицы, row — строка DataFrame (Series).
        # У iterrows() индекс выводится как Hashable, а setItem() требует int,
        # поэтому перебираем по позиционному диапазону, а строку берём через iloc.
        for i in range(len(df)):
            row = df.iloc[i]
            item_id = QTableWidgetItem(str(int(row['id'])))
            item_id.setFlags(item_id.flags() & ~Qt.ItemFlag.ItemIsEditable)
            self.works_table.setItem(i, 0, item_id)
            self.works_table.setItem(i, 1, QTableWidgetItem(str(row['name'])))
            self.works_table.setItem(i, 2, QTableWidgetItem(str(row['unit'])))
            self.works_table.setItem(i, 3, _cell(row['price_1'], True))
            self.works_table.setItem(i, 4, _cell(row['price_2'], True))
        self.works_table.blockSignals(False)

    def _filter_works(self):
        """Скрывает строки таблицы работ, не содержащие текст из поля поиска.

        Поиск регистронезависимый и выполняется по подстроке названия работы;
        пустая строка поиска показывает все записи.
        """
        q = self.works_filter_edit.text().strip().lower()
        for i in range(self.works_table.rowCount()):
            item = self.works_table.item(i, 1)
            if item:
                self.works_table.setRowHidden(i, bool(q and q not in item.text().lower()))

    def _on_works_double_click(self, row, col):
        """Переносит данные работы из таблицы в форму редактирования.

        Args:
            row (int): Номер строки таблицы (позиция, не id записи).
            col (int): Номер столбца — не используется.
        """
        df = self._db.get_works()
        if df.empty or row < 0 or row >= len(df):
            return
        rd = df.iloc[row]  # позиция строки таблицы соответствует позиции в df
        self.ref_work_name.setText(str(rd['name']))
        self.ref_work_unit.setText(str(rd['unit']))
        self.ref_work_price1.setValue(float(rd['price_1']))
        self.ref_work_price2.setValue(float(rd['price_2']))

    def _on_work_item_changed(self, item):
        """Сохраняет изменения ячейки таблицы работ в БД.

        Цена В1 и В2 проверяются на число: нечисловой или пустой ввод
        отклоняется, прежнее значение восстанавливается. При правке цены В2,
        если цена В1 пустая или равна нулю, цена В1 автоматически
        подставляется как В2 * koeff_work (коэффициент для работ из настроек)
        и обновляется в таблице. Явно введённый 0 в цену В1 сохраняется.
        """
        row = item.row()
        col = item.column()
        if col == 0:
            return  # ID не редактируется
        df = self._db.get_works()
        if df.empty or row >= len(df):
            return
        wid = int(df.iloc[row]['id'])
        val = item.text().strip()

        try:
            if col == 1:
                if val:
                    old_name = str(df.iloc[row]['name']).strip()
                    self._db.update_work(wid, name=val)
                    if val != old_name:
                        self._status.showMessage(
                            f"Работа переименована: {old_name} → {val}. "
                            "В уже добавленных блоках сметы имя не изменилось")
            elif col == 2:
                self._db.update_work(wid, unit=val)
            elif col == 3:
                num = _parse_number_or_none(val)
                if num is None:
                    old = f"{float(df.iloc[row]['price_1']):.2f}"
                    _restore_item_text(self.works_table, row, col, old)
                    self._status.showMessage(
                        "Цена В1 должна быть числом — значение восстановлено")
                    return
                # Явно введённый 0 сохраняем как 0: автоподстановка В1 от В2
                # не должна переписывать намеренное значение пользователя.
                price1 = num
                self._db.update_work(wid, price_1=price1)
                # Форматируем отображение
                self.works_table.blockSignals(True)
                _item(self.works_table, row, col).setText(f"{price1:.2f}")
                self.works_table.blockSignals(False)
            elif col == 4:
                num = _parse_number_or_none(val)
                if num is None:
                    old = f"{float(df.iloc[row]['price_2']):.2f}"
                    _restore_item_text(self.works_table, row, col, old)
                    self._status.showMessage(
                        "Цена В2 должна быть числом — значение восстановлено")
                    return
                price2 = num
                price1 = to_float(_item(self.works_table, row, 3).text())
                new_price1 = apply_price_koeff(price1, price2, self.koeff_work)
                self._db.update_work(wid, price_2=price2)
                self.works_table.blockSignals(True)
                _item(self.works_table, row, col).setText(f"{price2:.2f}")
                if new_price1 != price1:
                    self._db.update_work(wid, price_1=new_price1)
                    _item(self.works_table, row, 3).setText(f"{new_price1:.2f}")
                self.works_table.blockSignals(False)
            self._db.flush()
            self._refresh_works_combo()
            self._refresh_link_works_combo()
        except Exception as e:
            self._status.showMessage(f"Ошибка сохранения: {e}")

    def _add_work(self):
        """Добавляет работу из формы в базу и обновляет таблицы и списки.

        Если цена В1 пустая или равна нулю, а цена В2 задана, цена В1
        подставляется как В2 * koeff_price (коэффициент из настроек).
        Пустое название работы отклоняется с предупреждением.
        """
        name = self.ref_work_name.text().strip()
        unit = self.ref_work_unit.text().strip()
        p1 = self.ref_work_price1.value()
        p2 = self.ref_work_price2.value()
        if not name:
            QMessageBox.warning(self, "Ошибка", "Введите название работы.")
            return
        p1 = apply_price_koeff(p1, p2, self.koeff_work)
        self._db.add_work(name, unit, p1, p2)
        self._refresh_works_table()
        self._refresh_works_combo()
        self._refresh_link_works_combo()
        self._status.showMessage(f"Добавлена работа: {name}")
        self._clear_ref_work_fields()

    def _update_work(self):
        """Обновляет выбранную в таблице работу значениями из формы.

        Если цена В1 пустая или равна нулю, а цена В2 задана, цена В1
        подставляется как В2 * koeff_price (коэффициент из настроек).
        Если строка не выбрана или название не заполнено, показывается
        предупреждение и изменения не вносятся.
        """
        row = self.works_table.currentRow()
        if row < 0:
            QMessageBox.warning(self, "Ошибка", "Выберите работу.")
            return
        df = self._db.get_works()
        if df.empty or row >= len(df):
            return
        wid = int(df.iloc[row]['id'])
        old_name = str(df.iloc[row]['name']).strip()
        name = self.ref_work_name.text().strip()
        if not name:
            QMessageBox.warning(self, "Ошибка", "Введите название работы.")
            return
        p1 = apply_price_koeff(self.ref_work_price1.value(), self.ref_work_price2.value(), self.koeff_work)
        self._db.update_work(wid, name=name, unit=self.ref_work_unit.text().strip(),
                                price_1=p1, price_2=self.ref_work_price2.value())
        self._db.flush()
        self._refresh_works_table()
        self._refresh_works_combo()
        self._refresh_link_works_combo()
        if name != old_name:
            # Блоки сметы хранят имя работы как текст: переименование в
            # справочнике их не обновляет — предупреждаем пользователя.
            self._status.showMessage(
                f"Работа переименована: {old_name} → {name}. "
                "В уже добавленных блоках сметы имя не изменилось — "
                "используйте «Пересчитать» или добавьте работу заново")
        else:
            self._status.showMessage(f"Обновлена работа: {name}")

    def _delete_work(self):
        """Удаляет выбранную в таблице работу вместе со всеми её связями.

        Удаление подтверждается диалогом, так как вместе с работой
        удаляются привязанные к ней материалы.
        """
        row = self.works_table.currentRow()
        if row < 0:
            QMessageBox.warning(self, "Ошибка", "Выберите работу.")
            return
        df = self._db.get_works()
        if df.empty or row >= len(df):
            return
        name = df.iloc[row]['name']
        wid = int(df.iloc[row]['id'])
        if QMessageBox.question(self, "Подтверждение",
                                 f'Удалить работу "{name}" и все привязанные материалы?',
                                 QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
                                 QMessageBox.StandardButton.No) != QMessageBox.StandardButton.Yes:
            return
        self._db.delete_work(wid)
        self._refresh_works_table()
        self._refresh_works_combo()
        self._refresh_link_works_combo()
        self._status.showMessage(f"Удалена работа: {name}")

    def _clear_ref_work_fields(self):
        """Очищает форму работы: название, единицу измерения и обе цены."""
        self.ref_work_name.clear()
        self.ref_work_unit.clear()
        self.ref_work_price1.setValue(0)
        self.ref_work_price2.setValue(0)

    # =======================================================================
    # МАТЕРИАЛЫ: refresh, filter, CRUD
    # =======================================================================
    def _refresh_materials_table(self):
        """Перезаполняет таблицу материалов справочника из текущей базы.

        Сигналы таблицы на время заполнения отключаются, чтобы программная
        установка значений не интерпретировалась как правка пользователем.
        """
        self.materials_table.blockSignals(True)
        df = self._db.get_materials()
        self.materials_table.setRowCount(len(df))
        # Перебор по позиционному диапазону: у iterrows() индекс выводится как
        # Hashable, а setItem() требует int
        for i in range(len(df)):
            row = df.iloc[i]
            item_id = QTableWidgetItem(str(int(row['id'])))
            item_id.setFlags(item_id.flags() & ~Qt.ItemFlag.ItemIsEditable)
            self.materials_table.setItem(i, 0, item_id)
            self.materials_table.setItem(i, 1, QTableWidgetItem(str(row['name'])))
            self.materials_table.setItem(i, 2, QTableWidgetItem(str(row['unit'])))
            self.materials_table.setItem(i, 3, _cell(row['price_1'], True))
            self.materials_table.setItem(i, 4, _cell(row['price_2'], True))
        self.materials_table.blockSignals(False)

    def _filter_materials(self):
        """Скрывает строки таблицы материалов, не содержащие текст из поля поиска."""
        q = self.materials_filter_edit.text().strip().lower()
        for i in range(self.materials_table.rowCount()):
            item = self.materials_table.item(i, 1)
            if item:
                self.materials_table.setRowHidden(i, bool(q and q not in item.text().lower()))

    def _on_materials_double_click(self, row, col):
        """Переносит данные материала из строки таблицы в форму редактирования.

        Args:
            row (int): Номер строки таблицы (позиция, а не id записи).
            col (int): Номер колонки (не используется).
        """
        df = self._db.get_materials()
        if df.empty or row < 0 or row >= len(df):
            return
        rd = df.iloc[row]  # позиция строки таблицы соответствует позиции в df
        self.ref_mat_name.setText(str(rd['name']))
        self.ref_mat_unit.setText(str(rd['unit']))
        self.ref_mat_price1.setValue(float(rd['price_1']))
        self.ref_mat_price2.setValue(float(rd['price_2']))

    def _on_material_item_changed(self, item):
        """Сохраняет изменения ячейки таблицы материалов в БД.

        Цена В1 и В2 проверяются на число: нечисловой или пустой ввод
        отклоняется, прежнее значение восстанавливается. При правке цены В2,
        если цена В1 пустая или равна нулю, цена В1 автоматически
        подставляется как В2 * koeff_material (коэффициент для материалов из
        настроек) и обновляется в таблице. Явно введённый 0 в цену В1
        сохраняется.
        """
        row = item.row()
        col = item.column()
        if col == 0:
            return
        df = self._db.get_materials()
        if df.empty or row >= len(df):
            return
        mid = int(df.iloc[row]['id'])
        val = item.text().strip()

        try:
            if col == 1:
                if val:
                    self._db.update_material(mid, name=val)
            elif col == 2:
                self._db.update_material(mid, unit=val)
            elif col == 3:
                num = _parse_number_or_none(val)
                if num is None:
                    old = f"{float(df.iloc[row]['price_1']):.2f}"
                    _restore_item_text(self.materials_table, row, col, old)
                    self._status.showMessage(
                        "Цена В1 должна быть числом — значение восстановлено")
                    return
                # Явно введённый 0 сохраняем как 0: автоподстановка В1 от В2
                # не должна переписывать намеренное значение пользователя.
                price1 = num
                self._db.update_material(mid, price_1=price1)
                self.materials_table.blockSignals(True)
                _item(self.materials_table, row, col).setText(f"{price1:.2f}")
                self.materials_table.blockSignals(False)
            elif col == 4:
                num = _parse_number_or_none(val)
                if num is None:
                    old = f"{float(df.iloc[row]['price_2']):.2f}"
                    _restore_item_text(self.materials_table, row, col, old)
                    self._status.showMessage(
                        "Цена В2 должна быть числом — значение восстановлено")
                    return
                price2 = num
                price1 = to_float(_item(self.materials_table, row, 3).text())
                new_price1 = apply_price_koeff(price1, price2, self.koeff_material)
                self._db.update_material(mid, price_2=price2)
                self.materials_table.blockSignals(True)
                _item(self.materials_table, row, col).setText(f"{price2:.2f}")
                if new_price1 != price1:
                    self._db.update_material(mid, price_1=new_price1)
                    _item(self.materials_table, row, 3).setText(f"{new_price1:.2f}")
                self.materials_table.blockSignals(False)
            self._db.flush()
        except Exception as e:
            self._status.showMessage(f"Ошибка сохранения: {e}")

    def _add_material(self):
        """Добавляет материал из формы в базу и очищает форму.

        Если цена В1 пустая или равна нулю, а цена В2 задана, цена В1
        подставляется как В2 * koeff_price (коэффициент из настроек).
        Пустое название материала отклоняется с предупреждением.
        """
        name = self.ref_mat_name.text().strip()
        unit = self.ref_mat_unit.text().strip()
        p1 = self.ref_mat_price1.value()
        p2 = self.ref_mat_price2.value()
        if not name:
            QMessageBox.warning(self, "Ошибка", "Введите название материала.")
            return
        p1 = apply_price_koeff(p1, p2, self.koeff_material)
        self._db.add_material(name, unit, p1, p2)
        self._refresh_materials_table()
        self._status.showMessage(f"Добавлен материал: {name}")
        self._clear_ref_mat_fields()

    def _update_material(self):
        """Обновляет выбранный в таблице материал значениями из формы.

        Если цена В1 пустая или равна нулю, а цена В2 задана, цена В1
        подставляется как В2 * koeff_price (коэффициент из настроек).
        Требуется выделенная строка таблицы и непустое название материала.
        """
        row = self.materials_table.currentRow()
        if row < 0:
            QMessageBox.warning(self, "Ошибка", "Выберите материал.")
            return
        df = self._db.get_materials()
        if df.empty or row >= len(df):
            return
        mid = int(df.iloc[row]['id'])
        name = self.ref_mat_name.text().strip()
        if not name:
            QMessageBox.warning(self, "Ошибка", "Введите название материала.")
            return
        p1 = apply_price_koeff(self.ref_mat_price1.value(), self.ref_mat_price2.value(), self.koeff_material)
        self._db.update_material(mid, name=name, unit=self.ref_mat_unit.text().strip(),
                                     price_1=p1, price_2=self.ref_mat_price2.value())
        self._refresh_materials_table()
        self._status.showMessage(f"Обновлён материал: {name}")

    def _delete_material(self):
        """Удаляет выбранный в таблице материал после подтверждения пользователем."""
        row = self.materials_table.currentRow()
        if row < 0:
            QMessageBox.warning(self, "Ошибка", "Выберите материал.")
            return
        df = self._db.get_materials()
        if df.empty or row >= len(df):
            return
        name = df.iloc[row]['name']
        mid = int(df.iloc[row]['id'])
        if QMessageBox.question(self, "Подтверждение",
                                 f'Удалить материал "{name}"?',
                                 QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
                                 QMessageBox.StandardButton.No) != QMessageBox.StandardButton.Yes:
            return
        self._db.delete_material(mid)
        self._refresh_materials_table()
        self._status.showMessage(f"Удалён материал: {name}")

    def _clear_ref_mat_fields(self):
        """Очищает форму материала: название, единицу измерения и обе цены."""
        self.ref_mat_name.clear()
        self.ref_mat_unit.clear()
        self.ref_mat_price1.setValue(0)
        self.ref_mat_price2.setValue(0)

    # =======================================================================
    # СВЯЗИ
    # =======================================================================
    def _refresh_link_works_combo(self):
        """Обновляет список работ в выпадающем списке вкладки «Связи».

        Текущий выбор сохраняется, если такая работа ещё присутствует
        в справочнике; иначе выбирается первая работа из списка.
        """
        df = self._db.get_works()
        names = df['name'].tolist() if not df.empty else []
        cur = self.link_work_combo.currentText()
        self.link_work_combo.blockSignals(True)
        self.link_work_combo.clear()
        self.link_work_combo.addItems(names)
        if cur and cur in names:
            self.link_work_combo.setCurrentText(cur)
        elif names:
            self.link_work_combo.setCurrentIndex(0)
        self.link_work_combo.blockSignals(False)
        self._update_link_work_unit()

    def _update_link_work_unit(self):
        """Показывает единицу измерения выбранной работы справа от списка работ.

        Для пустого выбора или отсутствующей в справочнике работы выводится
        прочерк. Поле нередактируемое (QLabel).
        """
        wn = self.link_work_combo.currentText().strip()
        unit = ""
        if wn:
            work = self._db.get_work_by_name(wn)
            if work is not None:
                unit = str(work['unit']).strip()
                if unit.lower() in ("nan", "none"):
                    unit = ""
        self.link_work_unit_label.setText(unit if unit else "—")

    def _refresh_links_table(self):
        """Перезаполняет таблицу связей материалами выбранной работы.

        Строки таблицы: название материала, единица измерения, норма расхода
        В1/В2, цена В1/В2 и флаг округления объёма вверх. Пустой выбор работы
        или отсутствующая в базе работа дают пустую таблицу.
        """
        self.links_table.blockSignals(True)
        wn = self.link_work_combo.currentText().strip()
        if not wn:
            self.links_table.setRowCount(0)
            self.links_table.blockSignals(False)
            return
        wd = self._db.get_work_with_materials(wn)
        if wd is None:
            self.links_table.setRowCount(0)
            self.links_table.blockSignals(False)
            return
        mats = wd['materials']
        self.links_table.setRowCount(len(mats))
        for i, m in enumerate(mats):
            item_name = QTableWidgetItem(m['name'])
            item_name.setFlags(item_name.flags() & ~Qt.ItemFlag.ItemIsEditable)
            self.links_table.setItem(i, 0, item_name)
            item_unit = QTableWidgetItem(m['unit'])
            item_unit.setFlags(item_unit.flags() & ~Qt.ItemFlag.ItemIsEditable)
            self.links_table.setItem(i, 1, item_unit)
            self.links_table.setItem(i, 2, _cell(m['consumption_1'], True))
            self.links_table.setItem(i, 3, _cell(m['consumption_2'], True))
            self.links_table.setItem(i, 4, _cell(m['price_1'], True))
            self.links_table.setItem(i, 5, _cell(m['price_2'], True))
            item_round = QTableWidgetItem()
            item_round.setFlags(item_round.flags() & ~Qt.ItemFlag.ItemIsEditable | Qt.ItemFlag.ItemIsUserCheckable)
            item_round.setCheckState(Qt.CheckState.Checked if m.get('round_up', False) else Qt.CheckState.Unchecked)
            self.links_table.setItem(i, 6, item_round)
        self.links_table.blockSignals(False)

    def _on_link_item_changed(self, item):
        """Сохраняет изменения ячейки таблицы связей в БД.

        Колонки 2-3 (расход) сохраняются в связь work_materials.
        Колонки 4-5 (цена) сохраняются в карточку материала. Нечисловой или
        пустой ввод отклоняется, прежнее значение восстанавливается. При правке
        цены В2, если цена В1 пустая или равна нулю, цена В1 автоматически
        подставляется как В2 * koeff_price (коэффициент из настроек).
        Колонка 6 (чекбокс) — округление объёма вверх до целого.
        """
        row = item.row()
        col = item.column()
        if col in (0, 1):
            return

        wn = self.link_work_combo.currentText().strip()
        mn = _item(self.links_table, row, 0).text() if self.links_table.item(row, 0) else ""
        if not wn or not mn:
            return

        work = self._db.get_work_by_name(wn)
        mat = self._db.get_material_by_name(mn)
        if work is None or mat is None:
            return

        work_id = int(_series_value(work, 'id'))
        mat_id = int(_series_value(mat, 'id'))

        try:
            if col == 6:
                # Чекбокс округления
                round_up = item.checkState() == Qt.CheckState.Checked
                cons1 = to_float(_item(self.links_table, row, 2).text())
                cons2 = to_float(_item(self.links_table, row, 3).text())
                self._db.add_work_material_link(work_id, mat_id, cons1, cons2, round_up)
                self._db.flush()
                self._status.showMessage(f"Округление {'вкл' if round_up else 'выкл'}: {mn}")
                return

            val = _parse_number_or_none(item.text())
            if val is None:
                # Нечисловой/пустой ввод: не пишем в БД, восстанавливаем
                # прежнее значение из базы и предупреждаем пользователя.
                old_link = None
                if col in (2, 3):
                    wm = self._db.get_work_with_materials(wn)
                    if wm:
                        for m in wm.get('materials', []):
                            if m.get('name') == mn:
                                old_link = m
                                break
                if col in (2, 3) and old_link is not None:
                    key = 'consumption_1' if col == 2 else 'consumption_2'
                    _restore_item_text(self.links_table, row, col,
                                       f"{float(old_link[key]):.3f}")
                elif col in (4, 5) and old_link is not None:
                    key = 'price_1' if col == 4 else 'price_2'
                    _restore_item_text(self.links_table, row, col,
                                       f"{float(old_link[key]):.2f}")
                self._status.showMessage(
                    "Значение должно быть числом — изменение отменено")
                return

            if col == 2:
                self._db.add_work_material_link(work_id, mat_id, val,
                                                    to_float(_item(self.links_table, row, 3).text()))
            elif col == 3:
                self._db.add_work_material_link(work_id, mat_id,
                                                    to_float(_item(self.links_table, row, 2).text()), val)
            elif col == 4:
                # Явно введённый 0 сохраняем как 0 (см. _on_work_item_changed).
                self._db.update_material(mat_id, price_1=val)
            elif col == 5:
                price1 = to_float(_item(self.links_table, row, 4).text())
                new_price1 = apply_price_koeff(price1, val, self.koeff_material)
                self._db.update_material(mat_id, price_2=val)
                if new_price1 != price1:
                    self._db.update_material(mat_id, price_1=new_price1)
                    self.links_table.blockSignals(True)
                    _item(self.links_table, row, 4).setText(f"{new_price1:.2f}")
                    self.links_table.blockSignals(False)

            # Форматируем отображение
            self.links_table.blockSignals(True)
            item.setText(f"{val:.2f}" if col in (4, 5) else f"{val:.3f}")
            self.links_table.blockSignals(False)

            self._db.flush()
        except Exception as e:
            self._status.showMessage(f"Ошибка сохранения: {e}")

    def _add_link(self):
        """Добавляет связь работа→материал через серию диалогов выбора.

        Последовательно запрашивается материал, затем нормы расхода для
        вариантов 1 и 2. Отмена любого диалога прерывает добавление.
        """
        wn = self.link_work_combo.currentText().strip()
        if not wn:
            QMessageBox.warning(self, "Ошибка", "Выберите работу.")
            return
        df = self._db.get_materials()
        if df.empty:
            QMessageBox.warning(self, "Ошибка", "Нет материалов в справочнике.")
            return
        mat_names = df['name'].tolist()
        mat_name, ok = QInputDialog.getItem(self, "Выбор материала", "Материал:", mat_names, 0, False)
        if not ok:
            return
        work = self._db.get_work_by_name(wn)
        mat = self._db.get_material_by_name(mat_name)
        if work is None or mat is None:
            QMessageBox.critical(self, "Ошибка", "Не найдена работа или материал.")
            return
        c1, ok1 = QInputDialog.getDouble(self, "Расход В1", "Норма расхода В1:", 0.0, 0, 999999, 3)
        if not ok1:
            return
        c2, ok2 = QInputDialog.getDouble(self, "Расход В2", "Норма расхода В2:", 0.0, 0, 999999, 3)
        if not ok2:
            return
        self._db.add_work_material_link(int(_series_value(work, 'id')), int(_series_value(mat, 'id')), c1, c2)
        self._refresh_links_table()
        self._status.showMessage(f"Связь: {wn} → {mat_name}")

    def _remove_link(self):
        """Удаляет связь между выбранной работой и материалом из строки таблицы."""
        row = self.links_table.currentRow()
        if row < 0:
            QMessageBox.warning(self, "Ошибка", "Выберите связь.")
            return
        wn = self.link_work_combo.currentText().strip()
        mn = _item(self.links_table, row, 0).text() if self.links_table.item(row, 0) else ""
        if not wn or not mn:
            return
        work = self._db.get_work_by_name(wn)
        mat = self._db.get_material_by_name(mn)
        if work is None or mat is None:
            return
        self._db.remove_work_material_link(int(_series_value(work, 'id')), int(_series_value(mat, 'id')))
        self._refresh_links_table()
        self._status.showMessage(f"Связь удалена: {wn} → {mn}")

    # =======================================================================
    # ComboBox
    # =======================================================================
    def _refresh_works_combo(self):
        """Обновляет список работ в выпадающем списке вкладки «Смета».

        Текущий выбор сохраняется, если такая работа ещё есть в справочнике;
        иначе выбирается первая работа. Список справочника также запоминается
        в self.works_combo_list.
        """
        df = self._db.get_works()
        names = df['name'].tolist() if not df.empty else []
        cur = self.work_combo.currentText()
        self.work_combo.blockSignals(True)
        self.work_combo.clear()
        self.work_combo.addItems(names)
        if cur and cur in names:
            self.work_combo.setCurrentText(cur)
        elif names:
            self.work_combo.setCurrentIndex(0)
        self.work_combo.blockSignals(False)

    def _on_work_combo_changed(self, text):
        """Показывает цены выбранной работы на панели добавления.

        Args:
            text (str): Название работы из выпадающего списка. Для пустого
                текста и неизвестных работ цены не обновляются.
        """
        if not text:
            return
        work = self._db.get_work_by_name(text)
        if work is not None:
            self.price1_label.setText(f"{float(_series_value(work, 'price_1')):.2f}")
            self.price2_label.setText(f"{float(_series_value(work, 'price_2')):.2f}")

    # =======================================================================
    # Действия со сметой
    # =======================================================================
    def _add_work_row(self):
        """Добавляет в смету блок выбранной работы вместе с её материалами.

        Номер блока берётся из текущей длины сметы. Если работы нет в
        справочнике, показывается предупреждение с подсказкой, и смета
        не изменяется. Перед изменением состояние помещается в undo-стек.
        """
        work_name = self.work_combo.currentText().strip()
        if not work_name:
            QMessageBox.warning(self, "Ошибка", "Выберите или введите название работы.")
            return
        if not self._check_smeta_editable():
            return
        vol = self.vol_spin.value()
        block = build_work_block(work_name, vol, None, len(self.smeta_rows) + 1, self.db_mgr)
        if block is None:
            QMessageBox.warning(self, "Ошибка",
                                f'Работа "{work_name}" не найдена в справочнике.\n'
                                f'Сначала добавьте её во вкладку "Справочник → Работы".')
            return
        self._push_undo_state()
        self.smeta_rows.extend(block)
        self._save_draft("row_add_delete")
        self._update_table_from_rows()
        self._status.showMessage(f"Добавлена: {work_name} (объём: {vol})")

    def _show_section_dialog(self):
        """Открывает диалог управления разделами и применяет изменения.

        Новые разделы вставляются выше или ниже выбранной строки сметы
        (в диалоге выбирается положение). Если строка не выбрана, раздел
        добавляется в начало сметы. Удалённые разделы убираются из строк
        сметы, остальные строки сохраняют свои позиции. Предыдущее состояние
        кладётся в undo-стек, изменения сохраняются в черновик.
        """
        sel = self._smeta_table_selection.selectedRows()
        anchor_row = sel[0].row() if sel else self.smeta_table.currentRow()
        anchor_row = anchor_row if 0 <= anchor_row < len(self.smeta_rows) else None

        if not self._check_smeta_editable():
            return

        anchor_obj = None
        anchor_text = ""
        if anchor_row is not None:
            anchor_obj = self.smeta_rows[anchor_row]
            anchor_text = str(anchor_obj[1]).strip() if len(anchor_obj) > 1 else ""

        dlg = SectionDialog(self.sections, self, anchor_row=anchor_row, anchor_text=anchor_text)
        if dlg.exec() != QDialog.DialogCode.Accepted:
            return

        added = dlg.get_added_sections()
        removed = dlg.get_removed_sections()
        new_sections = dlg.get_sections()
        position = dlg.get_insert_position()
        if not added and not removed and new_sections == self.sections:
            return

        if added and anchor_row is not None:
            can_insert = (self._can_insert_section_below(anchor_row) if position == "below"
                          else self._can_insert_section_above(anchor_row))
            if not can_insert:
                QMessageBox.warning(
                    self, "Разделы",
                    "Нельзя вставить раздел в середину блока работы.\n"
                    "Выберите строку работы, итога по узлу или раздела."
                )
                return

        self._push_undo_state()

        if removed:
            removed_set = set(removed)
            self.smeta_rows = [
                r for r in self.smeta_rows
                if not (is_section(str(r[1]).strip()) and clean_name(str(r[1]).strip()) in removed_set)
            ]

        if added:
            section_rows = [
                ("", f"{SECTION_PREFIX}{name}", "", "", "", "", "", "", "", "", "")
                for name in added
            ]
            if anchor_row is None:
                insert_at = 0
            else:
                # Якорь ищем по объекту строки: удаление разделов могло
                # сдвинуть номера строк, но сами кортежи сохранены.
                insert_at = next((i for i, r in enumerate(self.smeta_rows) if r is anchor_obj), 0)
                if position == "below":
                    insert_at += 1
            self.smeta_rows[insert_at:insert_at] = section_rows

        self.sections = new_sections
        self.smeta_rows = rebuild_smeta(self.smeta_rows)
        self._update_table_from_rows()
        self._save_draft("section_create")

        if added:
            if anchor_row is None:
                where = "в начало сметы"
            else:
                where = "выше" if position == "above" else "ниже"
                where += " выбранной строки"
            self._status.showMessage(f"Раздел(ы) добавлены {where}")
        elif removed:
            self._status.showMessage("Раздел(ы) удалены")

    def _show_startup_db_dialog(self):
        """Показывает диалог выбора базы данных при запуске, если настройки недоступны.

        Returns:
            bool: True, если пользователь выбрал базу; False при отмене.
        """
        dlg = DatabaseStartupDialog()
        if dlg.exec() != QDialog.DialogCode.Accepted:
            return False

        action, folder, name = dlg.get_result()
        if not folder or not name:
            return False

        self.db_folder = folder
        self.db_name = name
        self._save_settings()
        return True

    def _show_new_database_dialog(self):
        """Показывает диалог создания новой базы данных."""
        dlg = NewDatabaseDialog(self)
        if dlg.exec() == QDialog.DialogCode.Accepted:
            new_folder, new_name = dlg.get_values()
            if not new_folder or not new_name:
                QMessageBox.warning(self, "Ошибка", "Укажите папку и имя базы данных.")
                return

            # Подтверждение
            reply = QMessageBox.question(
                self, "Подтверждение",
                f'Создать новую базу "{new_name}" в папке:\n{new_folder}\n\n'
                f"Текущая база будет закрыта. Черновик будет сохранён.",
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
                QMessageBox.StandardButton.No,
            )
            if reply != QMessageBox.StandardButton.Yes:
                return

            # Создаём новую базу
            try:
                os.makedirs(new_folder, exist_ok=True)
                self._switch_database(new_folder, new_name)

                self._status.showMessage(f"База создана: {os.path.join(new_folder, new_name + '.db')}")
                QMessageBox.information(self, "База создана",
                                       f"Новая база данных создана:\n{os.path.join(new_folder, new_name + '.db')}")
            except Exception as e:
                QMessageBox.critical(self, "Ошибка создания базы", str(e))

    def _recalc_smeta(self):
        """Полностью пересчитывает смету по актуальным данным справочника.

        В отличие от простого пересчёта производных величин, смета заново
        собирается по справочнику: берутся текущие цены и единицы измерения
        работ, состав материалов, нормы расхода и флаги округления. Поэтому
        изменения связей (добавление/удаление материала у работы, правка
        нормы) применяются к уже составленной смете. Работы, отсутствующие в
        справочнике, остаются без изменений.

        Если в ячейках сметы (нормы расхода или цены) ранее были локальные
        правки пользователя, перед пересчётом показывается диалог выбора
        источника данных:
        - «Из справочника» — значения норм и цен заменяются актуальными
          данными справочника (локальные правки теряются);
        - «Локальные правки» — сохраняются введённые пользователем нормы и
          цены, пересчитываются только производные величины (объёмы, суммы,
          итоги);
        - «Отмена» — пересчёт не выполняется.

        Перед пересчётом текущее состояние сохраняется в undo-стек, поэтому
        пересчёт можно отменить (Ctrl+Z).
        """
        use_reference = True
        if not self._check_smeta_editable():
            return
        if self._smeta_local_edits:
            choice = self._ask_recalc_source()
            if choice == "cancel":
                return
            use_reference = (choice == "reference")

        self._push_undo_state()
        if self.db_mgr is not None:
            try:
                self._db.flush()
            except Exception as e:
                self._status.showMessage(f"Не удалось сохранить базу: {e}")

        if use_reference:
            self.smeta_rows = resync_smeta_with_db(self.smeta_rows, None, self.db_mgr)
            self._smeta_local_edits = False
            message = "Смета пересчитана по справочнику"
        else:
            # Оставляем локальные нормы и цены пользователя, пересчитываем
            # только производные величины.
            self.smeta_rows = rebuild_smeta(self.smeta_rows)
            message = "Смета пересчитана с учётом локальных правок"

        self._update_table_from_rows()
        self._save_draft("recalc")
        self._status.showMessage(message)

    def _ask_recalc_source(self):
        """Спрашивает у пользователя источник данных для пересчёта сметы.

        Вызывается, когда в ячейках сметы есть локальные правки норм расхода
        или цен. Пользователь выбирает, заменить ли их данными справочника
        или сохранить свои значения.

        Returns:
            str: ``"reference"`` — брать нормы и цены из справочника,
                ``"local"`` — использовать локальные правки,
                ``"cancel"`` — отменить пересчёт.
        """
        msg = QMessageBox(self)
        msg.setWindowTitle("Пересчёт сметы")
        msg.setIcon(QMessageBox.Icon.Question)
        msg.setText(
            "В ячейках сметы есть локальные правки норм расхода или цен.\n\n"
            "Откуда брать расход и цены при пересчёте?"
        )
        btn_reference = msg.addButton("Из справочника", QMessageBox.ButtonRole.AcceptRole)
        btn_local = msg.addButton("Использовать локальные правки", QMessageBox.ButtonRole.ActionRole)
        btn_cancel = msg.addButton("Отмена", QMessageBox.ButtonRole.RejectRole)
        msg.setDefaultButton(btn_local)
        msg.exec()

        clicked = msg.clickedButton()
        if clicked == btn_reference:
            return "reference"
        if clicked == btn_local:
            return "local"
        return "cancel"

    # =======================================================================
    # Блокировка сметы при смене базы
    # =======================================================================
    def _db_key(self):
        """Возвращает нормализованный путь к файлу активной базы данных."""
        return os.path.normcase(
            os.path.abspath(os.path.join(self.db_folder, self.db_name + ".db")))

    def _confirm_save_before_switch(self):
        """Спрашивает о сохранении несохранённых изменений сметы перед сменой базы.

        Returns:
            bool: True — переключение можно продолжать, False — пользователь
                отменил смену базы или сохранить файл не удалось.
        """
        if not self._smeta_unsaved or not self.smeta_rows:
            return True

        msg = QMessageBox(self)
        msg.setWindowTitle("Смена базы данных")
        msg.setIcon(QMessageBox.Icon.Question)
        msg.setText(
            "В смете есть несохранённые изменения.\n\n"
            "Сохранить смету в файл перед сменой базы?"
        )
        btn_save = msg.addButton("Сохранить в файл", QMessageBox.ButtonRole.AcceptRole)
        btn_skip = msg.addButton("Продолжить без сохранения", QMessageBox.ButtonRole.ActionRole)
        btn_cancel = msg.addButton("Отмена", QMessageBox.ButtonRole.RejectRole)
        msg.setDefaultButton(btn_save)
        msg.exec()

        clicked = msg.clickedButton()
        if clicked is None or clicked == btn_cancel:
            return False
        if clicked == btn_save:
            if not self._do_export_to_excel():
                return False
            self._smeta_unsaved = False
        return True

    def _update_smeta_lock(self):
        """Блокирует или разблокирует редактирование сметы при смене базы.

        Старая смета остаётся открытой на экране, но её значения норм и цен
        относятся к прежнему справочнику, поэтому кнопки добавления работ из
        новой базы и пересчёта блокируются, а вкладка показывает плашку
        «База изменена, редактирование недоступно». Разблокировка выполняется
        при создании новой сметы, её очистке или импорте из Excel.
        """
        locked = (bool(self.smeta_rows) and self._smeta_db_key is not None
                  and self._smeta_db_key != self._db_key())
        self._smeta_locked = locked
        if not locked:
            # Пустая смета или смета текущей базы — привязываем к активной базе.
            self._smeta_db_key = self._db_key()
        for widget in (self.work_combo, self.vol_spin,
                       self.btn_add_work, self.btn_recalc):
            widget.setEnabled(not locked)
        self.smeta_lock_banner.setVisible(locked)
        if locked:
            self._status.showMessage("База изменена, редактирование недоступно")

    def _rebind_smeta_to_db(self):
        """Привязывает текущую смету к активной базе и снимает блокировку."""
        self._smeta_db_key = self._db_key()
        self._update_smeta_lock()

    def _check_smeta_editable(self):
        """Проверяет, разрешено ли редактирование сметы.

        Returns:
            bool: True — редактирование разрешено; False — смета относится к
                другой базе (пользователю показано предупреждение).
        """
        if not self._smeta_locked:
            return True
        QMessageBox.warning(
            self, "Редактирование недоступно",
            "База изменена, редактирование сметы недоступно.\n\n"
            "Создайте новую смету, очистите её или импортируйте из Excel, "
            "чтобы продолжить работу с текущим справочником."
        )
        return False


    def _clear_smeta(self):
        """Очищает смету полностью после подтверждения пользователем.

        Сбрасываются строки сметы, разделы и название; старое состояние
        сохраняется в undo-стек, поэтому очистку можно отменить.
        """
        if QMessageBox.question(self, "Подтверждение", "Очистить всю смету?",
                                 QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
                                 QMessageBox.StandardButton.No) != QMessageBox.StandardButton.Yes:
            return
        self._push_undo_state()
        self.smeta_rows = []
        self.sections = []
        self.smeta_title = "Смета"
        self._smeta_local_edits = False
        self.title_edit.setText(self.smeta_title)
        self._update_table_from_rows()
        self._update_totals()
        self._save_draft("row_add_delete")
        # Смета очищена — привязываем её к активной базе и снимаем блокировку.
        self._rebind_smeta_to_db()
        self._status.showMessage("Смета очищена")

    # =======================================================================
    # Обновление таблицы и итогов
    # =======================================================================
    def _update_table_from_rows(self):
        """Отрисовывает self.smeta_rows в таблице сметы.

        Каждой ячейке в UserRole сохраняется вся строка целиком — это
        используется обработчиками редактирования. Строки оформляются по типу:
        раздел — фиолетовый фон, работа — жёлтый фон и полужирный шрифт,
        материал — обычный шрифт, итог — синий фон и полужирный шрифт.
        В конце пересчитываются итоги.
        """
        self.smeta_table.setRowCount(len(self.smeta_rows))
        for r_idx, row in enumerate(self.smeta_rows):
            for c_idx in range(len(CALC_HEADERS)):
                val = row[c_idx] if c_idx < len(row) else ""
                ra = c_idx in (COL_NUM, COL_COST1, COL_COST2, COL_NORM1, COL_NORM2,
                               COL_VOL1, COL_VOL2, COL_PRICE1, COL_PRICE2)
                item = _cell(val, ra)
                item.setData(Qt.ItemDataRole.UserRole, list(row))
                self.smeta_table.setItem(r_idx, c_idx, item)

            name = str(row[1]).strip() if len(row) > 1 else ""
            if is_section(name):
                bg = QColor(225, 190, 231)
                for c in range(len(CALC_HEADERS)):
                    it = self.smeta_table.item(r_idx, c)
                    if it: it.setBackground(bg)
            elif is_work(name):
                bg = QColor(255, 242, 204)
                for c in range(len(CALC_HEADERS)):
                    it = self.smeta_table.item(r_idx, c)
                    if it:
                        it.setBackground(bg)
                        it.setFont(QFont(FONT_FAMILY, FONT_SIZE, QFont.Weight.Bold))
            elif is_material(name):
                for c in range(len(CALC_HEADERS)):
                    it = self.smeta_table.item(r_idx, c)
                    if it:
                        it.setFont(QFont(FONT_FAMILY, FONT_SIZE, QFont.Weight.Normal))
            elif is_total(name):
                bg = QColor(189, 215, 238)
                for c in range(len(CALC_HEADERS)):
                    it = self.smeta_table.item(r_idx, c)
                    if it:
                        it.setBackground(bg)
                        it.setFont(QFont(FONT_FAMILY, FONT_SIZE, QFont.Weight.Bold))

        self._update_totals()

    def _update_totals(self):
        """Обновляет строку итогов: суммы В1 и В2 с доп. расходами, экономию и её %.

        Итоги считаются так же, как в экспортируемом Excel: к суммам узлов
        («ИТОГО ПО УЗЛУ») прибавляются накладные, подъёмные механизмы, вывоз
        мусора и бетононасос. В процентах показывается доля экономии В1
        (ранее выводилась доля В2 от В1 — подпись «Экономия» вводила в заблуждение).
        """
        t1, t2 = compute_grand_totals(self.smeta_rows)
        t1 = round(t1 + self.extra_overhead1 + self.extra_lifting1 +
                   self.extra_trash1 + self.extra_betonopump1, 2)
        t2 = round(t2 + self.extra_overhead2 + self.extra_lifting2 +
                   self.extra_trash2 + self.extra_betonopump2, 2)
        savings = round(t1 - t2, 2)
        savings_pct = (savings / t1 * 100.0) if t1 > 0 else 0.0
        self.lbl_total1.setText(f"Итого В1: {t1:,.2f} руб.")
        self.lbl_total2.setText(f"Итого В2: {t2:,.2f} руб.")
        self.lbl_savings.setText(f"Экономия: {savings:,.2f} руб. ({savings_pct:.1f}%)")

    # =======================================================================
    # Редактирование ячеек
    # =======================================================================
    def _on_cell_double_click(self, row, col):
        """Открывает диалог редактирования ячейки таблицы сметы.

        Поведение зависит от типа строки: для раздела меняется его название
        (изменение попадает и в self.sections), для работы — любые
        редактируемые колонки, для материала — только нормы расхода и цены
        (EDITABLE_WORK / EDITABLE_MAT). Строки итогов не редактируются.

        Args:
            row (int): Номер строки сметы.
            col (int): Номер колонки (см. константы COL_*).

        Любое принятое изменение сохраняет undo-состояние, пересобирает
        смету (rebuild_smeta), обновляет таблицу и черновик.
        """
        if row < 0 or row >= len(self.smeta_rows):
            return
        if not self._check_smeta_editable():
            return
        row_data = list(self.smeta_rows[row])
        name = str(row_data[1]).strip()

        if is_section(name):
            try:
                new_name, ok = QInputDialog.getText(self, "Редактирование раздела",
                                                 "Название раздела:",
                                                 QLineEdit.EchoMode.Normal,
                                                 clean_name(name))
                if ok and new_name:
                    self._push_undo_state()
                    idx = self.sections.index(clean_name(name)) if clean_name(name) in self.sections else -1
                    if idx >= 0:
                        self.sections[idx] = new_name
                    row_data[1] = f"{SECTION_PREFIX}{new_name}"
                    self.smeta_rows[row] = tuple(row_data)
                    # Синхронизируем список на случай, если раздела в нём не было.
                    self._sync_sections_from_rows()
                    self._update_table_from_rows()
                    self._save_draft("cell_edit")
                return
            except Exception:
                # Неудача
                logger.exception("Не удалось редактировать название раздела двойным кликом: %s", name)

        editable = EDITABLE_WORK if is_work(name) else (EDITABLE_MAT if is_material(name) else set())
        if not editable or col not in editable:
            return

        cur = row_data[col]
        cur_str = str(cur).replace(",", ".") if cur else "0"
        try:
            cur_num = float(cur_str)
        except (ValueError, TypeError):
            cur_num = 0.0

        decimals = 3 if col in (COL_NORM1, COL_NORM2, COL_VOL1, COL_VOL2) else 2
        val, ok = QInputDialog.getDouble(self, "Редактирование",
                                          f"Значение ({CALC_HEADERS[col]}):",
                                          cur_num, 0.0, 99999999, decimals)
        if ok:
            self._push_undo_state()
            row_data[col] = round(val, 3) if col in (COL_NORM1, COL_NORM2, COL_VOL1, COL_VOL2) else round(val, 2)
            # Правка нормы расхода или цены — это локальное изменение, которое
            # может расходиться со справочником. Запоминаем, чтобы при пересчёте
            # предложить пользователю выбор источника данных.
            if col in (COL_NORM1, COL_NORM2, COL_PRICE1, COL_PRICE2):
                self._smeta_local_edits = True
            self.smeta_rows[row] = tuple(row_data)
            self.smeta_rows = rebuild_smeta(self.smeta_rows)
            self._update_table_from_rows()
            self._save_draft("cell_edit")
            self._status.showMessage(f"Изменено: {CALC_HEADERS[col]} = {val}")

    # =======================================================================
    # Контекстное меню
    # =======================================================================
    def _show_table_context_menu(self, pos):
        """Показывает контекстное меню таблицы сметы.

        Пункты: копировать/вставить значение, удалить выделенные строки,
        создать раздел выше/ниже выделенной строки. Пункты создания разделов
        добавляются только при наличии выделения и остаются неактивными,
        если вставка раздела в этом месте разрушила бы блок работы.

        Args:
            pos: Позиция курсора в координатах вьюпорта таблицы.
        """
        menu = QMenu(self)
        act_copy = QAction("📋 Копировать", self)
        act_copy.triggered.connect(self._copy_cell)
        menu.addAction(act_copy)
        act_paste = QAction("📌 Вставить", self)
        act_paste.triggered.connect(self._paste_cell)
        menu.addAction(act_paste)
        menu.addSeparator()
        act_delete = QAction("🗑 Удалить", self)
        act_delete.triggered.connect(self._delete_selected_rows)
        menu.addAction(act_delete)

        # Пункты создания разделов
        sel = self._smeta_table_selection.selectedRows()
        if sel:
            r = sel[0].row()
            if 0 <= r < len(self.smeta_rows):
                row_name = str(self.smeta_rows[r][1]).strip()

                # «Создать раздел выше» — можно в начале сметы, над работой, над разделом, над итогом
                can_insert_above = self._can_insert_section_above(r)
                act_above = QAction("📑 Создать раздел выше", self)
                act_above.setEnabled(can_insert_above)
                act_above.triggered.connect(lambda: self._create_section_above(r))
                menu.addAction(act_above)

                # «Создать раздел ниже» — можно после раздела, после работы (без материалов), после итога
                can_insert_below = self._can_insert_section_below(r)
                act_below = QAction("📑 Создать раздел ниже", self)
                act_below.setEnabled(can_insert_below)
                act_below.triggered.connect(lambda: self._create_section_below(r))
                menu.addAction(act_below)

        menu.exec(self._smeta_viewport.mapToGlobal(pos))

    def _can_insert_section_above(self, row: int) -> bool:
        """Проверяет, можно ли вставить раздел выше строки.

        Можно в начале сметы, над строкой раздела, над строкой работы,
        над строкой ИТОГО ПО УЗЛУ.
        Нельзя в середине блока работы (над материалом).
        """
        if row < 0 or row >= len(self.smeta_rows):
            return False

        name = str(self.smeta_rows[row][1]).strip()

        # Начало сметы — всегда можно
        if row == 0:
            return True

        # Над разделом, работой, итогом — можно
        if is_section(name) or is_work(name) or is_total(name):
            return True

        # Над материалом — нельзя (середина блока)
        return False

    def _can_insert_section_below(self, row: int) -> bool:
        """Проверяет, можно ли вставить раздел ниже строки.

        Можно после раздела, после итога, после работы (если за ней нет
        материалов — работа без материалов или последний блок).
        Нельзя после материала (середина блока).
        """
        if row < 0 or row >= len(self.smeta_rows):
            return False

        name = str(self.smeta_rows[row][1]).strip()

        # После раздела или итога — всегда можно
        if is_section(name) or is_total(name):
            return True

        # После работы — можно только если за ней нет материалов
        if is_work(name):
            next_row = row + 1
            # Если это последняя строка — можно
            if next_row >= len(self.smeta_rows):
                return True
            next_name = str(self.smeta_rows[next_row][1]).strip()
            # Если следующая строка — раздел, итог или конец — можно
            if not is_material(next_name):
                return True
            # Если следующая — материал, значит работа с материалами — нельзя
            return False

        # После материала — нельзя (середина блока)
        return False

    def _sync_sections_from_rows(self):
        """Синхронизирует ``self.sections`` со строками сметы.

        Список разделов в диалоге «Разделы» берётся из ``self.sections``,
        поэтому любое вставка/удаление/переименование строки-раздела должно
        обновлять его: иначе раздел, созданный через контекстное меню,
        не попадал в список и не мог быть удалён.

        Порядок элементов соответствует порядку строк в смете.
        """
        self.sections = [
            clean_name(str(r[1]).strip())
            for r in self.smeta_rows
            if is_section(str(r[1]).strip())
        ]

    def _create_section_above(self, row: int):
        """Создаёт новый раздел выше указанной строки."""
        if not self._check_smeta_editable():
            return
        name, ok = QInputDialog.getText(
            self, "Новый раздел",
            "Название нового раздела:",
            QLineEdit.EchoMode.Normal,
            "",
            flags=Qt.WindowType.Window,
            inputMethodHints=Qt.InputMethodHint.ImhNone,
        )
        if not ok or not name.strip():
            return

        self._push_undo_state()
        section_row = ("", f"{SECTION_PREFIX}{name.strip()}", "", "", "", "", "", "", "", "", "")
        self.smeta_rows.insert(row, section_row)
        self.smeta_rows = rebuild_smeta(self.smeta_rows)
        self._sync_sections_from_rows()
        self._update_table_from_rows()
        self._save_draft("section_create")
        self._status.showMessage(f"Раздел создан выше строки {row + 1}")

    def _create_section_below(self, row: int):
        """Создаёт новый раздел ниже указанной строки."""
        if not self._check_smeta_editable():
            return
        name, ok = QInputDialog.getText(
            self, "Новый раздел",
            "Название нового раздела:",
            QLineEdit.EchoMode.Normal,
            "",
            flags=Qt.WindowType.Window,
            inputMethodHints=Qt.InputMethodHint.ImhNone,
        )
        if not ok or not name.strip():
            return

        self._push_undo_state()
        section_row = ("", f"{SECTION_PREFIX}{name.strip()}", "", "", "", "", "", "", "", "", "")
        self.smeta_rows.insert(row + 1, section_row)
        self.smeta_rows = rebuild_smeta(self.smeta_rows)
        self._sync_sections_from_rows()
        self._update_table_from_rows()
        self._save_draft("section_create")
        self._status.showMessage(f"Раздел создан ниже строки {row + 1}")

    def _copy_cell(self):
        """Запоминает значение выделенной ячейки сметы для последующей вставки.

        Без выделения и для строк, вышедших за пределы self.smeta_rows,
        ничего не делает.
        """
        sel = self.smeta_table.selectedItems()
        if not sel:
            return
        r, c = sel[0].row(), sel[0].column()
        if r < 0 or r >= len(self.smeta_rows):
            return
        self.copied_value = self.smeta_rows[r][c] if c < len(self.smeta_rows[r]) else None
        self.copied_row = r
        self._status.showMessage("Значение скопировано")

    def _paste_cell(self):
        """Вставляет запомненное значение в выделенную ячейку и пересчитывает смету.

        Ничего не делает, если копирование ещё не выполнялось или нет
        корректного выделения. Перед вставкой состояние кладётся в undo-стек.
        """
        if self.copied_value is None:
            return
        if not self._check_smeta_editable():
            return
        # Копировать можно только числовое значение: иначе проверка числа
        # ниже отклоняла бы и нормальные строки (названия и т.п.).
        if _parse_number_or_none(self.copied_value) is None:
            self._status.showMessage(
                "Скопировать можно только числовое значение")
            return
        sel = self.smeta_table.selectedItems()
        if not sel:
            return
        r, c = sel[0].row(), sel[0].column()
        if r < 0 or r >= len(self.smeta_rows) or c >= len(CALC_HEADERS):
            return
        # Вставка разрешена только в редактируемые колонки строки: номер,
        # название, ед. изм., стоимость и строки ИТОГО/РАЗДЕЛ не вставляются.
        target_name = str(self.smeta_rows[r][1]).strip()
        editable = (EDITABLE_WORK if is_work(target_name)
                    else (EDITABLE_MAT if is_material(target_name) else set()))
        if c not in editable:
            self._status.showMessage(
                "Вставка в эту колонку недоступна для выбранной строки")
            return
        # Копированное значение должно быть числом: «1e», «1e10» и подобный
        # ввод не принимается, иначе в ячейку попадает 10000000000.00.
        num = _parse_number_or_none(self.copied_value)
        if num is None:
            self._status.showMessage(
                "Запомненное значение не является числом — вставка отменена")
            return
        # Проверка undo-состояния выполняется до записи в смету.
        self._push_undo_state()
        row_data = list(self.smeta_rows[r])
        row_data[c] = num
        # Вставка нормы расхода или цены в строку работы/материала — локальное
        # изменение, учитываемое при выборе источника данных в пересчёте.
        if (is_work(target_name) or is_material(target_name)) and \
                c in (COL_NORM1, COL_NORM2, COL_PRICE1, COL_PRICE2):
            self._smeta_local_edits = True
        self.smeta_rows[r] = tuple(row_data)
        self.smeta_rows = rebuild_smeta(self.smeta_rows)
        self._update_table_from_rows()
        self._save_draft("paste_value")

    def _delete_selected_rows(self):
        """Удаляет выделенные строки из сметы с пересчётом.

        Если выделена работа — удаляются также все её материалы и строка
        «ИТОГО ПО УЗЛУ». Если выделен только материал — удаляется только он.
        Разделы и итоговые строки удаляются по отдельности.
        """
        selected = {idx.row() for idx in self._smeta_table_selection.selectedRows()}
        if not selected:
            return
        if not self._check_smeta_editable():
            return

        self._push_undo_state()

        # Расширяем набор: для каждой выделенной работы добавляем её материалы и итог
        to_delete = set(selected)
        for row in sorted(selected):
            if row >= len(self.smeta_rows):
                continue
            name = str(self.smeta_rows[row][1]).strip()
            if is_work(name):
                r = row + 1
                while r < len(self.smeta_rows):
                    rname = str(self.smeta_rows[r][1]).strip()
                    if is_material(rname):
                        to_delete.add(r)
                        r += 1
                    elif is_total(rname):
                        to_delete.add(r)
                        break
                    else:
                        break

        # Удаляем строки с конца, чтобы не сбивать индексы
        for row in sorted(to_delete, reverse=True):
            if row < len(self.smeta_rows):
                self.smeta_rows.pop(row)

        self.smeta_rows = rebuild_smeta(self.smeta_rows)
        # Удаляем строки-разделы — значит, список разделов тоже обновляем.
        self._sync_sections_from_rows()
        self._update_table_from_rows()
        self._save_draft("row_add_delete")
        self._status.showMessage(f"Удалено строк: {len(to_delete)}")

    # =======================================================================
    # Черновик
    # =======================================================================
    def _autosave_event_enabled(self, event):
        """Проверяет, разрешено ли автосохранение для указанного события.

        В режиме «по времени» любое событие лишь помечает черновик изменённым,
        поэтому проверка считается пройденной. В режиме «по условиям» запись
        выполняется только для событий, включённых в настройках.

        Args:
            event (str): ключ события из constants.AUTOSAVE_EVENTS.

        Returns:
            bool: True, если автосохранение по этому событию разрешено.
        """
        if self.autosave_mode == AUTOSAVE_MODE_INTERVAL:
            return True
        return bool(self.autosave_events.get(event, True))

    def _apply_autosave_settings(self):
        """Применяет настройки автосохранения: интервал и запуск таймера.

        В режиме «по времени» запускает периодический таймер, в режиме
        «по условиям» — останавливает его.
        """
        if self.autosave_mode == AUTOSAVE_MODE_INTERVAL:
            interval_ms = max(1, int(self.autosave_interval_min)) * 60_000
            self._autosave_timer.setInterval(interval_ms)
            self._autosave_timer.start()
        else:
            self._autosave_timer.stop()

    def _autosave_tick(self):
        """Срабатывает по таймеру в режиме автосохранения «по времени».

        Пишет черновик, только если смета изменялась с момента последней записи.
        """
        if self.autosave_mode != AUTOSAVE_MODE_INTERVAL:
            return
        if not self._draft_dirty:
            return
        self._save_draft_now()
        self._status.showMessage(
            f"Черновик автосохранён (каждые {self.autosave_interval_min} мин)")

    def _save_draft(self, event="any"):
        """Откладывает автосохранение черновика с учётом настроек.

        В режиме «по условиям» запись планируется (с дебаунсом), только если
        событие ``event`` включено в настройках. В режиме «по времени» вызов
        лишь помечает черновик изменённым — файл пишет периодический таймер
        (``_autosave_tick``). Для немедленной записи (например, при явном
        сохранении или закрытии) используйте ``_save_draft_now()``.

        Args:
            event (str): ключ события из constants.AUTOSAVE_EVENTS.
        """
        if not self._autosave_event_enabled(event):
            return
        if self.autosave_mode == AUTOSAVE_MODE_INTERVAL:
            self._draft_dirty = True
            return
        self._draft_timer.start(self._DRAFT_DEBOUNCE_MS)

    def _save_draft_now(self):
        """Немедленно записывает черновик сметы в файл."""
        self._draft_timer.stop()
        draft_path = self._draft_path()
        try:
            current_state = {
                'rows': [list(r) for r in self.smeta_rows],
                'title': self.smeta_title,
                'sections': list(self.sections),
                'extra': (self.extra_overhead1, self.extra_overhead2,
                          self.extra_lifting1, self.extra_lifting2,
                          self.extra_trash1, self.extra_trash2,
                          self.extra_betonopump1, self.extra_betonopump2),
                'local_edits': self._smeta_local_edits,
            }
            draft = {
                'current_state': current_state,
                'timestamp': datetime.now().isoformat(),
            }
            with open(draft_path, 'w', encoding='utf-8') as f:
                json.dump(draft, f, ensure_ascii=False, indent=2)
            self._draft_dirty = False
        except Exception as e:
            self._status.showMessage(f"Ошибка сохранения черновика: {e}")

    def _load_draft(self):
        """Загружает черновик сметы и запоминает его состояние на момент запуска.

        Снимок файла нужен для режима «Выйти без сохранения»: автосохранение
        пишет черновик при каждом изменении, поэтому без отката к снимку
        отмена сохранения не имела бы эффекта.
        """
        draft_path = self._draft_path()
        self._startup_draft_path = draft_path
        self._startup_draft_snapshot = None
        if not os.path.exists(draft_path):
            return
        try:
            with open(draft_path, 'rb') as f:
                self._startup_draft_snapshot = f.read()
        except Exception:
            # Не удалось прочитать — откат при выходе будет запрещён
            logger.exception("Не удалось прочитать черновик на старте: %s", draft_path)
            self._startup_draft_path = None
            return
        try:
            draft = json.loads(self._startup_draft_snapshot.decode('utf-8'))
            current = draft.get('current_state')
            if current is None:
                return
            self._restore_state(current)
            self._smeta_unsaved = False
            self._status.showMessage("Черновик восстановлен")
        except Exception as e:
            self._status.showMessage(f"Ошибка загрузки черновика: {e}")

    def _restore_startup_draft(self):
        """Откатывает файл черновика к состоянию на момент запуска приложения.

        Вызывается при закрытии окна, если пользователь выбрал «Выйти без
        сохранения». Если на старте файла черновика не было — он удаляется.
        При переключении базы снимок обновляется в _switch_database, поэтому
        откат всегда работает для текущей базы.
        """
        draft_path = self._draft_path()
        try:
            if self._startup_draft_snapshot is None:
                # Файла не было на старте — удаляем черновик
                if os.path.exists(draft_path):
                    os.remove(draft_path)
            else:
                with open(draft_path, 'wb') as f:
                    f.write(self._startup_draft_snapshot)
        except Exception as e:
            self._status.showMessage(f"Ошибка отката черновика: {e}")

    def _refresh_startup_draft_snapshot(self):
        """Обновляет снимок черновика для текущей базы данных.

        Вызывается при переключении базы: читает файл черновика новой базы
        (если он есть) в `_startup_draft_snapshot` и запоминает путь.
        Это обеспечивает корректную работу «Выйти без сохранения» после
        смены базы в том же сеансе.
        """
        draft_path = self._draft_path()
        self._startup_draft_path = draft_path
        self._startup_draft_snapshot = None
        if os.path.exists(draft_path):
            try:
                with open(draft_path, 'rb') as f:
                    self._startup_draft_snapshot = f.read()
            except Exception:
                # Не удалось прочитать — снимок остаётся None,
                # при выходе черновик будет удалён
                logger.exception("Не удалось прочитать снимок черновика: %s", draft_path)


    # =======================================================================
    # Экспорт / Импорт
    # =======================================================================
    def _export_to_excel(self):
        """Открывает диалог сохранения сметы в Excel."""
        if not self._do_export_to_excel():
            return
        self._status.showMessage("Экспорт завершён")
        QMessageBox.information(self, "Экспорт", "Смета экспортирована успешно.")

    def _import_from_excel(self):
        """Загружает смету из ранее экспортированного Excel-файла.

        Читает лист «Смета» (структура сметы) и, если он есть, служебный лист
        «Meta» — пары «работа + материал» с нормами расхода и ценами. По листу
        Meta в справочник добавляются отсутствующие работы, материалы и связи,
        поэтому блоки импортируемых работ собираются вместе с материалами.
        """
        path, _ = QFileDialog.getOpenFileName(
            self, "Выберите файл Excel", self.export_folder, "Excel (*.xlsx)"
        )
        if not path:
            return
        try:
            import openpyxl
            wb = openpyxl.load_workbook(path, data_only=True)
            if "Смета" not in wb.sheetnames:
                QMessageBox.warning(self, "Ошибка", "Нет листа 'Смета'.")
                return
            ws = wb["Смета"]
            values = [list(row) for row in ws.iter_rows(values_only=True)]
            parsed = parse_exported_sheet(values)
            seq = parsed['sequence']
            if not seq:
                QMessageBox.warning(self, "Ошибка", "Не удалось распознать строки сметы.")
                return

            # Справочник пополняем до сборки блоков: build_work_block берёт
            # материалы и нормы именно из него.
            meta_stats = None
            if "Meta" in wb.sheetnames:
                meta_values = [list(row) for row in wb["Meta"].iter_rows(values_only=True)]
                meta_records = parse_meta_sheet(meta_values)
                if meta_records:
                    meta_stats = self._restore_reference_from_meta(meta_records)

            self._push_undo_state()
            self.smeta_rows = []
            self.sections = []
            
            if parsed['title']: 
                self.smeta_title = parsed['title'] 
            self.title_edit.setText(self.smeta_title)

            self.extra_overhead1 = self.extra_overhead2 = 0.0
            self.extra_lifting1 = self.extra_lifting2 = 0.0
            self.extra_trash1 = self.extra_trash2 = 0.0
            self.extra_betonopump1 = self.extra_betonopump2 = 0.0
            self.extra_overhead1, self.extra_overhead2 = parsed['overhead']
            self.extra_lifting1, self.extra_lifting2 = parsed['lifting']
            self.extra_trash1, self.extra_trash2 = parsed['lifting_trash']
            if 'betonopump' in parsed:
                self.extra_betonopump1, self.extra_betonopump2 = parsed['betonopump']
            self._update_extra_table()

            skipped = []
            for item in seq:
                if item[0] == 'section':
                    self.sections.append(item[1])
                    section_row = ("", f"{SECTION_PREFIX}{item[1]}", "", "", "", "", "", "", "", "", "")
                    self.smeta_rows.append(section_row)
                elif item[0] == 'work':
                    block = build_work_block(item[1], item[2], None, len(self.smeta_rows) + 1, self.db_mgr)
                    if block:
                        self.smeta_rows.extend(block)
                    elif item[1] not in skipped:
                        skipped.append(item[1])

            self.smeta_rows = rebuild_smeta(self.smeta_rows)
            self._update_table_from_rows()
            self._save_draft("import_switch")
            # Импортированная смета собрана по активной базе — снимаем блокировку.
            self._rebind_smeta_to_db()

            self._refresh_works_table()
            self._refresh_materials_table()
            self._refresh_works_combo()
            self._refresh_link_works_combo()

            self._status.showMessage(f"Импорт: {path}")
            msg = f"Смета импортирована:\n{path}"
            if meta_stats:
                w_added, m_added, l_added = meta_stats
                if w_added or m_added or l_added:
                    msg += ("\n\nПо листу Meta добавлено в справочник:\n"
                            f"  работ — {w_added}, материалов — {m_added}, связей — {l_added}")
                else:
                    msg += "\n\nЛист Meta: справочник уже содержит все связи."
            else:
                msg += "\n\nЛист Meta отсутствует — связи не восстанавливались."
            if skipped:
                shown = ", ".join(skipped[:5])
                if len(skipped) > 5:
                    shown += f" … (+{len(skipped) - 5})"
                msg += f"\n\nНет в справочнике, пропущено ({len(skipped)}): {shown}"
            QMessageBox.information(self, "Импорт", msg)
        except Exception as e:
            QMessageBox.critical(self, "Ошибка импорта", str(e))

    def _restore_reference_from_meta(self, records):
        """Пополняет справочник по служебному листу Meta.

        Добавляет отсутствующие работы и материалы и создаёт недостающие связи
        работа→материал с нормами расхода из файла. Существующие записи не
        изменяются: цены и нормы справочника остаются источником актуальных
        значений для пересчёта сметы.

        Args:
            records (list[dict]): записи, возвращённые parse_meta_sheet().

        Returns:
            tuple(int, int, int): (работ добавлено, материалов добавлено,
                связей создано).
        """
        works_added = materials_added = links_added = 0

        for rec in records:
            work_name = rec['work']
            work = self._db.get_work_by_name(work_name)
            if work is None:
                wp1 = apply_price_koeff(rec['work_price_1'], rec['work_price_2'], self.koeff_work)
                work_id = self._db.add_work(work_name, rec['work_unit'], wp1, rec['work_price_2'])
                works_added += 1
            else:
                work_id = int(_series_value(work, 'id'))

            mat_name = rec['material']
            if not mat_name:
                continue
            mat = self._db.get_material_by_name(mat_name)
            if mat is None:
                mp1 = apply_price_koeff(rec['mat_price_1'], rec['mat_price_2'], self.koeff_material)
                mat_id = self._db.add_material(mat_name, rec['mat_unit'], mp1, rec['mat_price_2'])
                materials_added += 1
            else:
                mat_id = int(_series_value(mat, 'id'))

            if self._db.has_work_material_link(work_id, mat_id):
                continue
            self._db.add_work_material_link(work_id, mat_id, rec['consumption_1'],
                                               rec['consumption_2'], rec['round_up'])
            links_added += 1

        if works_added or materials_added or links_added:
            self._db.flush()
        return works_added, materials_added, links_added

    # =======================================================================
    # Закрытие
    # =======================================================================
    def closeEvent(self, a0):
        """Сохраняет черновик и состояние окна при закрытии.

        Если выбран режим «Выйти без сохранения» (`_skip_draft_save_on_close`),
        черновик не сохраняется, а файл откатывается к состоянию на момент
        запуска. Параметры интерфейса (ширины колонок, геометрия, настройки)
        и база данных сохраняются в любом случае.

        Имя параметра совпадает с базовым (``QWidget.closeEvent``) — иначе
        статический анализатор считает переопределение несовместимым.
        """
        # Останавливаем таймеры, чтобы они не обращались к удалённым виджетам
        self.killTimer(self.datetime_timer)
        poll_timer = getattr(self, "_db_poll_timer", None)
        if poll_timer is not None:
            poll_timer.stop()
        autosave_timer = getattr(self, "_autosave_timer", None)
        if autosave_timer is not None:
            autosave_timer.stop()
        if self._skip_draft_save_on_close:
            self._restore_startup_draft()
        elif self._autosave_event_enabled("close_window"):
            # Сохраняем при закрытии, если разрешено событие «Закрытие окна»
            # (в режиме «по времени» — всегда, чтобы записать накопленное).
            self._save_draft_now()
        self._skip_draft_save_on_close = False
        self._save_column_widths()
        self._save_window_geometry()
        self._save_settings()
        if self.db_mgr:
            self.db_mgr.flush()
            self.db_mgr.close()
        if a0 is not None:
            a0.accept()


    # =======================================================================
    # Слоты
    # =======================================================================
    def _on_title_changed(self, text):
        self.smeta_title = text.strip() if text else "Смета"

    # =======================================================================
    # Доп. расходы — таблица
    # =======================================================================
    def _update_extra_table(self):
        """Заполняет таблицу дополнительных расходов значениями из переменных экземпляра.
        
        Синхронизирует отображение таблицы extra_table с текущими значениями
        всех статей доп. расходов (накладные, подъёмные, вывоз мусора, бетононасос).
        Вызывается при загрузке черновика, импорте из Excel и восстановлении состояния.

        Сигналы таблицы блокируются: программная установка текста иначе
        порождала cellChanged → _on_extra_table_changed → лишний push в
        undo-стек и очистку redo-стека (Ctrl+Y переставал работать).
        """
        self.extra_table.blockSignals(True)
        try:
            _item(self.extra_table, 0, 1).setText(f"{self.extra_overhead1:.2f}")
            _item(self.extra_table, 0, 2).setText(f"{self.extra_overhead2:.2f}")
            _item(self.extra_table, 1, 1).setText(f"{self.extra_lifting1:.2f}")
            _item(self.extra_table, 1, 2).setText(f"{self.extra_lifting2:.2f}")
            _item(self.extra_table, 2, 1).setText(f"{self.extra_trash1:.2f}")
            _item(self.extra_table, 2, 2).setText(f"{self.extra_trash2:.2f}")
            _item(self.extra_table, 3, 1).setText(f"{self.extra_betonopump1:.2f}")
            _item(self.extra_table, 3, 2).setText(f"{self.extra_betonopump2:.2f}")
        finally:
            self.extra_table.blockSignals(False)

    def _on_extra_table_changed(self, row, col):
        """Слот, вызываемый при изменении ячейки таблицы дополнительных расходов.
        
        Считывает все значения из таблицы extra_table в соответствующие переменные
        экземпляра, затем сохраняет черновик и пересчитывает итоговые суммы.
        
        Args:
            row (int): индекс изменённой строки (не используется, читаются все строки).
            col (int): индекс изменённой колонки (не используется, читаются все колонки).
        """
        self._push_undo_state()
        self.extra_overhead1 = to_float(_item(self.extra_table, 0, 1).text())
        self.extra_overhead2 = to_float(_item(self.extra_table, 0, 2).text())
        self.extra_lifting1 = to_float(_item(self.extra_table, 1, 1).text())
        self.extra_lifting2 = to_float(_item(self.extra_table, 1, 2).text())
        self.extra_trash1 = to_float(_item(self.extra_table, 2, 1).text())
        self.extra_trash2 = to_float(_item(self.extra_table, 2, 2).text())
        self.extra_betonopump1 = to_float(_item(self.extra_table, 3, 1).text())
        self.extra_betonopump2 = to_float(_item(self.extra_table, 3, 2).text())
        self._save_draft("extra_change")
        self._update_totals()

    def _on_extra_cell_double_click(self, row, col):
        """Обрабатывает двойной клик по ячейке таблицы дополнительных расходов.
        
        Создаёт временный QDoubleSpinBox, позиционированный поверх ячейки,
        для удобного редактирования числовых значений. При завершении редактирования
        сохраняет значение в ячейку и эмулирует сигнал cellChanged.
        
        Args:
            row (int): строка ячейки.
            col (int): колонка ячейки (0 — текстовое поле, игнорируется).
        """
        if col == 0:
            return  # текстовое поле — не редактируем
        current_text = _item(self.extra_table, row, col).text()
        current_val = to_float(current_text)

        spin = QDoubleSpinBox(self)
        spin.setRange(0, 99999999)
        spin.setDecimals(2)
        spin.setValue(current_val)
        spin.setFixedWidth(140)
        spin.setAlignment(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)

        # Позиционируем spin над ячейкой.
        # У QTableWidget нет cellRect(), но есть visualRect() — он возвращает
        # QRect ячейки в координатах вьюпорта (для ячеек без содержимого
        # visualItemRect() вернул бы пустой прямоугольник).
        rect = self.extra_table.visualRect(self._extra_model.index(row, col))
        header_h = self._extra_hheader.height()
        viewport = self._extra_viewport
        pos = self.extra_table.mapToGlobal(viewport.pos() + rect.topLeft())

        spin.move(pos.x(), pos.y() + header_h - 2)
        spin.show()
        spin.raise_()

        def on_spin_finished():
            """Завершает редактирование: записывает значение и удаляет spinbox."""
            val = spin.value()
            _item(self.extra_table, row, col).setText(f"{val:.2f}")
            self.extra_table.cellChanged.emit(row, col)
            spin.deleteLater()

        spin.editingFinished.connect(on_spin_finished)

    # =======================================================================
    # Сохранение / Загрузка ширин колонок и геометрии окна
    # =======================================================================
    def _save_column_widths(self):
        """Сохраняет ширины колонок всех таблиц в JSON-файл.
        
        Собирает текущие ширины колонок шести таблиц (smeta_table, works_table,
        materials_table, links_table, extra_table, split_table) и записывает их в
        файл column_widths.json в папке базы данных. Вызывается при изменении
        ширины любой колонки (сигнал sectionResized) и при закрытии окна.
        """
        try:
            widths = {
                "smeta_table": self._get_widths(self.smeta_table),
                "works_table": self._get_widths(self.works_table),
                "materials_table": self._get_widths(self.materials_table),
                "links_table": self._get_widths(self.links_table),
                "extra_table": self._get_widths(self.extra_table),
                "split_table": self._get_widths(self.split_table),
            }
            path = self._column_widths_path()
            with open(path, "w", encoding="utf-8") as f:
                json.dump(widths, f, ensure_ascii=False)
        except Exception:
            logger.exception("Не удалось сохранить ширины колонок")

    @staticmethod
    def _column_count(table):
        """Возвращает количество колонок таблицы для любого её типа.

        У QTableWidget есть собственный метод columnCount(), у QTableView его
        нет — число колонок берётся из модели.

        Args:
            table (QTableWidget | QTableView): таблица.

        Returns:
            int: количество колонок (0, если модель ещё не установлена).
        """
        if isinstance(table, QTableWidget):
            return table.columnCount()
        model = table.model()
        return model.columnCount() if model is not None else 0

    @classmethod
    def _get_widths(cls, table):
        """Возвращает список текущих ширин колонок таблицы.

        Args:
            table (QTableWidget | QTableView): таблица.

        Returns:
            list[int]: ширины колонок в пикселях.
        """
        return [table.columnWidth(c) for c in range(cls._column_count(table))]

    def _load_column_widths(self):
        """Загружает ширины колонок всех таблиц из JSON-файла.
        
        Читает файл column_widths.json из папки базы данных и применяет
        сохранённые ширины ко всем шести таблицам. Если файл отсутствует
        или повреждён, метод завершается без ошибок. Вызывается при
        инициализации главного окна.
        """
        try:
            path = self._column_widths_path()
            if not os.path.exists(path):
                return
            with open(path, "r", encoding="utf-8") as f:
                widths = json.load(f)

            self._apply_widths(self.smeta_table, widths.get("smeta_table"))
            self._apply_widths(self.works_table, widths.get("works_table"))
            self._apply_widths(self.materials_table, widths.get("materials_table"))
            self._apply_widths(self.links_table, widths.get("links_table"))
            self._apply_widths(self.extra_table, widths.get("extra_table"))
            self._apply_widths(self.split_table, widths.get("split_table"))
        except Exception:
            logger.exception("Не удалось загрузить ширины колонок")

    @classmethod
    def _apply_widths(cls, table, widths):
        """Применяет список ширин к таблице, если количество колонок совпадает.
        
        Args:
            table (QTableWidget | QTableView): таблица, к которой применяются ширины.
            widths (list[int] | None): список ширин колонок в пикселях.
                Если None или длина не совпадает с количеством колонок таблицы,
                метод завершается без изменений.
        """
        if widths is None or len(widths) != cls._column_count(table):
            return
        for col, w in enumerate(widths):
            try:
                table.setColumnWidth(col, int(w))
            except (ValueError, OverflowError):
                pass

    def _save_window_geometry(self):
        """Сохраняет размер и позицию главного окна в HEX-файл.
        
        Использует QMainWindow.saveGeometry() для сериализации состояния окна
        (размер, позиция, состояние развёрнутости) и записывает его в hex-строку
        в файл window_geometry.hex в папке базы данных. Вызывается при закрытии
        окна (closeEvent).
        """
        try:
            geo = self.saveGeometry()
            path = self._window_geometry_path()
            with open(path, "w", encoding="utf-8") as f:
                f.write(geo.data().hex())
        except Exception:
            logger.exception("Не удалось сохранить геометрию окна")

    def _load_window_geometry(self):
        """Загружает размер и позицию главного окна из HEX-файла.
        
        Читает hex-строку из файла window_geometry.hex и восстанавливает
        состояние окна через QMainWindow.restoreGeometry(). Если файл
        отсутствует или повреждён, окно открывается с размером по умолчанию.
        Вызывается при инициализации главного окна.
        """
        try:
            path = self._window_geometry_path()
            if not os.path.exists(path):
                return False
            with open(path, "r", encoding="utf-8") as f:
                hex_str = f.read().strip()

            if not hex_str:
                return False
            
            if not self.restoreGeometry(QByteArray.fromHex(hex_str.encode("ascii"))):
                logger.warning("Геометрия окна не восстановлена (файл повреждён или от другой версии Qt)")
                return False
            return True
        except Exception:
            logger.exception("Не удалось загрузить геометрию окна")
            return False

    # =======================================================================
    # Сохранение / Загрузка настроек
    # =======================================================================
    def _load_settings(self):
        """Загружает настройки приложения из JSON-файла в рабочей папке.
        
        Читает файл settings.json и восстанавливает пути к папкам базы данных
        и экспорта, а также коэффициент цены В1 от В2.
        Вызывается при инициализации главного окна до создания БД.
        Пути проверяются на доступность: если папка недоступна для записи,
        используется значение по умолчанию.
        Устанавливает self._settings_db_valid = True, если файл настроек
        существует и путь к базе данных доступен.
        """
        try:
            path = os.path.join(_get_base_dir(), SETTINGS_FILE)
            if not os.path.exists(path):
                return
            with open(path, "r", encoding="utf-8") as f:
                settings = json.load(f)
            if "db_folder" in settings:
                candidate = settings["db_folder"]
                if _is_dir_writable(candidate):
                    self.db_folder = candidate
                    self._settings_db_valid = True
                else:
                    logger.warning("Папка БД из настроек недоступна: %s. Используется: %s",
                                   candidate, self.db_folder)
            if "export_folder" in settings:
                candidate = settings["export_folder"]
                if _is_dir_writable(candidate):
                    self.export_folder = candidate
                else:
                    logger.warning("Папка экспорта из настроек недоступна: %s. Используется: %s",
                                   candidate, self.export_folder)
            if "koeff_work" in settings:
                self.koeff_work = settings["koeff_work"]
            elif "koeff_price" in settings:
                # Обратная совместимость со старой настройкой koeff_price
                self.koeff_work = settings["koeff_price"]
                self.koeff_material = settings["koeff_price"]
            if "koeff_material" in settings:
                self.koeff_material = settings["koeff_material"]

            # История действий (Undo/Redo): лимит запоминаемых действий.
            try:
                undo_limit = int(settings.get("undo_limit", UNDO_LIMIT_DEFAULT))
            except (TypeError, ValueError):
                undo_limit = UNDO_LIMIT_DEFAULT
            self.undo_limit = max(UNDO_LIMIT_MIN, min(UNDO_LIMIT_MAX, undo_limit))

            # Автосохранение черновика: режим, интервал и перечень условий.
            mode = settings.get("autosave_mode", AUTOSAVE_MODE_EVENTS)
            self.autosave_mode = (mode if mode in (AUTOSAVE_MODE_EVENTS, AUTOSAVE_MODE_INTERVAL)
                                  else AUTOSAVE_MODE_EVENTS)
            try:
                interval = int(settings.get("autosave_interval_min",
                                            AUTOSAVE_INTERVAL_DEFAULT_MIN))
            except (TypeError, ValueError):
                interval = AUTOSAVE_INTERVAL_DEFAULT_MIN
            self.autosave_interval_min = max(AUTOSAVE_INTERVAL_MIN,
                                             min(AUTOSAVE_INTERVAL_MAX, interval))
            saved_events = settings.get("autosave_events")
            if isinstance(saved_events, dict):
                for key, _ in AUTOSAVE_EVENTS:
                    if key in saved_events:
                        self.autosave_events[key] = bool(saved_events[key])
        except Exception:
            logger.exception("Не удалось загрузить настройки")

    def _save_settings(self):
        """Сохраняет настройки приложения в JSON-файл в рабочей папке.
        
        Записывает текущие значения db_folder, export_folder, koeff_work и
        koeff_material в файл settings.json. Вызывается после сохранения
        настроек в диалоге и при закрытии окна.
        """
        try:
            settings = {
                "db_folder": self.db_folder,
                "export_folder": self.export_folder,
                "koeff_work": self.koeff_work,
                "koeff_material": self.koeff_material,
                "undo_limit": self.undo_limit,
                "autosave_mode": self.autosave_mode,
                "autosave_interval_min": self.autosave_interval_min,
                "autosave_events": dict(self.autosave_events),
            }
            path = os.path.join(_get_base_dir(), SETTINGS_FILE)
            with open(path, "w", encoding="utf-8") as f:
                json.dump(settings, f, ensure_ascii=False, indent=2)
        except Exception:
            logger.exception("Не удалось сохранить настройки в %s", SETTINGS_FILE)
            try:
                self._status.showMessage(
                    "Не удалось сохранить настройки — подробности в smeta.log")
            except Exception:
                pass

    # =======================================================================
    # Справка / Настройки
    # =======================================================================
    def _show_about(self):
        QMessageBox.about(
            self, f"О программе — {APP_TITLE}",
            f"{APP_TITLE}\n\n"
            "Приложение для составления смет с поддержкой двух вариантов цены.\n\n"
            "Автор: Крезуб Павел (@pto_plus) | Лицензия: MIT\n\n"
            "Технологии: Python 3, PyQt6, SQLite, pandas, openpyxl, xlsxwriter, python_calamine\n\n"
            "Функционал:\n"
            "• Справочник работ и материалов с ценами В1 и В2\n"
            "• Импорт сплит-формы ФГИС ЦС и справочник цен с НДС 22%\n"
            "• Автоматический расчёт материалов по нормам расхода\n"
            "• Сравнение вариантов стоимости и расчёт экономии\n"
            "• Экспорт в Excel с формулами и форматированием\n"
            "• Импорт смет из Excel с восстановлением структуры\n"
            "• Черновик сметы с автосохранением\n"
            "• Управление разделами сметы\n"
            "• Дополнительные расходы: накладные, подъёмные механизмы, вывоз мусора\n"
            "• Создание и переключение между базами данных\n\n"
            "Горячие клавиши:\n"
            "Ctrl+S — Сохранить черновик\n"
            "Ctrl+E — Экспорт в Excel\n"
            "Ctrl+I — Импорт из Excel\n"
            "Ctrl+R — Обновить справочник из базы\n"
            "Ctrl+Z — Отменить действие\n"
            "Ctrl+Y — Повторить действие\n"
            "Ctrl+W — Добавить работу\n"
            "Ctrl+D — Добавить раздел\n"
            "Ctrl+Q — Выход\n\n"
            "Документация: https://gitflic.ru/project/pto_plus/smeta/blob/raw?file=README.md\n"
            "Обратная связь: vremyanca@list.ru",
        )

    def show_settings(self):
        dlg = SettingsDialog(self)
        dlg.set_values({
            'folder': self.db_folder,
            'export': self.export_folder,
            'koeff_work': self.koeff_work,
            'koeff_material': self.koeff_material,
            'undo_limit': self.undo_limit,
            'autosave_mode': self.autosave_mode,
            'autosave_interval_min': self.autosave_interval_min,
            'autosave_events': self.autosave_events,
        })
        if dlg.exec() == QDialog.DialogCode.Accepted:
            values = dlg.get_values()
            if values['folder']:
                self.db_folder = values['folder']
            if values['export']:
                self.export_folder = values['export']
            self.koeff_work = values['koeff_work']
            self.koeff_material = values['koeff_material']
            self.undo_limit = values['undo_limit']
            self.autosave_mode = values['autosave_mode']
            self.autosave_interval_min = values['autosave_interval_min']
            self.autosave_events = values['autosave_events']
            # Новый лимит применяем сразу: лишние состояния из стека отбрасываем.
            if len(self._undo_stack) > self.undo_limit:
                self._undo_stack = self._undo_stack[-self.undo_limit:]
            self._apply_autosave_settings()
            self._update_koeff_label()
            self._save_settings()
            self._status.showMessage("Настройки сохранены")

    # =======================================================================
    # Undo / Redo
    # =======================================================================
    def _push_undo_state(self):
        """Сохраняет текущее состояние в undo-стек."""
        # Любое изменение сметы — несохранённые данные (до выгрузки в файл).
        self._smeta_unsaved = True
        state = {
            'rows': [list(r) for r in self.smeta_rows],
            'title': self.smeta_title,
            'sections': list(self.sections),
            'extra': (self.extra_overhead1, self.extra_overhead2,
                      self.extra_lifting1, self.extra_lifting2,
                      self.extra_trash1, self.extra_trash2,
                      self.extra_betonopump1, self.extra_betonopump2),
            'local_edits': self._smeta_local_edits,
        }
        self._undo_stack.append(state)
        # Ограничиваем размер undo-стека настройкой undo_limit,
        # чтобы память не росла бесконечно
        if len(self._undo_stack) > self.undo_limit:
            self._undo_stack = self._undo_stack[-self.undo_limit:]
        self._redo_stack.clear()  # Очищаем redo-стек при новом действии

    def _undo(self):
        """Отменяет последнее действие со сметой (Ctrl+Z).

        Текущее состояние кладётся в redo-стек, затем восстанавливается
        верхнее состояние из undo-стека. Пустой стек — сообщение в статус-баре.
        """
        if not self._undo_stack:
            self._status.showMessage("Нечего отменять")
            return
        state = self._undo_stack.pop()
        self._redo_stack.append({
            'rows': [list(r) for r in self.smeta_rows],
            'title': self.smeta_title,
            'sections': list(self.sections),
            'extra': (self.extra_overhead1, self.extra_overhead2,
                      self.extra_lifting1, self.extra_lifting2,
                      self.extra_trash1, self.extra_trash2,
                      self.extra_betonopump1, self.extra_betonopump2),
            'local_edits': self._smeta_local_edits,
        })
        self._restore_state(state)
        self._status.showMessage("Действие отменено (Ctrl+Z)")

    def _redo(self):
        """Повторяет ранее отменённое действие (Ctrl+Y).

        Зеркало _undo: текущее состояние кладётся в undo-стек, восстанавливается
        верхнее состояние из redo-стека. Пустой стек — сообщение в статус-баре.
        """
        if not self._redo_stack:
            self._status.showMessage("Нечего повторять")
            return
        state = self._redo_stack.pop()
        self._undo_stack.append({
            'rows': [list(r) for r in self.smeta_rows],
            'title': self.smeta_title,
            'sections': list(self.sections),
            'extra': (self.extra_overhead1, self.extra_overhead2,
                      self.extra_lifting1, self.extra_lifting2,
                      self.extra_trash1, self.extra_trash2,
                      self.extra_betonopump1, self.extra_betonopump2),
            'local_edits': self._smeta_local_edits,
        })
        self._restore_state(state)
        self._status.showMessage("Действие повторено (Ctrl+Y)")

    def _restore_state(self, state):
        """Восстанавливает состояние сметы из сохранённого словаря.
        
        Применяет сохранённые данные (строки сметы, название, разделы,
        дополнительные расходы) к текущему состоянию окна. Корректно
        обрабатывает как старые версии черновика (6 значений extra),
        так и новые (8 значений с бетононасосом).
        
        Args:
            state (dict): словарь состояния с ключами 'rows', 'title',
                'sections', 'extra'.
        """
        self.smeta_rows = [tuple(r) for r in state['rows']]
        self.smeta_title = state['title']
        self.sections = state['sections']
        self.title_edit.setText(self.smeta_title)
        extra = state['extra']
        self.extra_overhead1, self.extra_overhead2 = extra[0], extra[1]
        self.extra_lifting1, self.extra_lifting2 = extra[2], extra[3]
        self.extra_trash1, self.extra_trash2 = extra[4], extra[5]
        if len(extra) >= 8:
            self.extra_betonopump1, self.extra_betonopump2 = extra[6], extra[7]
        else:
            self.extra_betonopump1 = self.extra_betonopump2 = 0.0
        self._smeta_local_edits = bool(state.get('local_edits', False))
        self._update_extra_table()
        self._update_table_from_rows()

    # =======================================================================
    # Действия
    # =======================================================================
    def _new_smeta(self):
        """Создаёт новую смету через диалог выбора способа.

        Пользователю предлагаются три варианта: пустая смета, смета из базы
        данных или отмена (при отмене или закрытии диалога ничего не меняется).
        При выборе «Смета из базы данных» в смету добавляются все работы
        справочника с объёмом 1. Предыдущее состояние сохраняется в undo-стек.
        """
        msg = QMessageBox(self)
        msg.setWindowTitle("Новая смета")
        msg.setText(
            "Как создать новую смету?\n\n"
            "Текущая смета будет заменена (можно отменить через Ctrl+Z)."
        )
        msg.setIcon(QMessageBox.Icon.Question)
        btn_empty = msg.addButton("Пустая смета", QMessageBox.ButtonRole.AcceptRole)
        btn_from_db = msg.addButton("Смета из базы данных", QMessageBox.ButtonRole.ActionRole)
        btn_cancel = msg.addButton("Отмена", QMessageBox.ButtonRole.RejectRole)
        msg.setDefaultButton(btn_empty)
        msg.exec()

        clicked = msg.clickedButton()
        if clicked is None or clicked == btn_cancel:
            return

        rows = []
        works_count = 0
        if clicked == btn_from_db:
            if self.db_mgr is None:
                QMessageBox.warning(self, "Ошибка", "Нет соединения с базой данных.")
                return
            works_df = self.db_mgr.get_works()
            if works_df is None or works_df.empty:
                QMessageBox.warning(self, "Ошибка", "В справочнике нет работ.")
                return
            for work_name in works_df['name'].astype(str).str.strip():
                if not work_name:
                    continue
                block = build_work_block(work_name, 1.0, None, len(rows) + 1, self.db_mgr)
                if block:
                    rows.extend(block)
                    works_count += 1

        self._push_undo_state()
        self.smeta_rows = rows
        self.sections = []
        self.smeta_title = "Смета"
        self._smeta_local_edits = False
        self.extra_overhead1 = self.extra_overhead2 = 0.0
        self.extra_lifting1 = self.extra_lifting2 = 0.0
        self.extra_trash1 = self.extra_trash2 = 0.0
        self.extra_betonopump1 = self.extra_betonopump2 = 0.0
        self.title_edit.setText(self.smeta_title)
        self.extra_table.blockSignals(True)
        try:
            self._update_extra_table()
        finally:
            self.extra_table.blockSignals(False)
        self._update_table_from_rows()
        self._save_draft("row_add_delete")
        # Новая смета собрана по активной базе — снимаем блокировку.
        self._rebind_smeta_to_db()
        if clicked == btn_from_db:
            self._status.showMessage(f"Создана смета из базы данных (работ: {works_count})")
        else:
            self._status.showMessage("Создана пустая смета")

    def _show_exit_dialog(self):
        """Показывает диалог выхода с выбором действия."""
        msg = QMessageBox(self)
        msg.setWindowTitle("Выход")
        msg.setText("Выберите действие:")
        msg.setIcon(QMessageBox.Icon.Question)
        
        btn_save_file = msg.addButton("Сохранить в файл", QMessageBox.ButtonRole.AcceptRole)
        btn_save_draft = msg.addButton("Сохранить черновик", QMessageBox.ButtonRole.ApplyRole)
        btn_exit_no_save = msg.addButton("Выйти без сохранения", QMessageBox.ButtonRole.DestructiveRole)
        btn_cancel = msg.addButton("Отмена", QMessageBox.ButtonRole.RejectRole)
        
        msg.exec()
        
        if msg.clickedButton() == btn_save_file:
            if self._do_export_to_excel():
                self.close()
        elif msg.clickedButton() == btn_save_draft:
            self._save_draft_now()
            self.close()
        elif msg.clickedButton() == btn_exit_no_save:
            # Выход без сохранения: при закрытии черновик будет откачен
            # к состоянию на момент запуска приложения.
            self._skip_draft_save_on_close = True
            self.close()

    def _do_export_to_excel(self):
        """Выполняет экспорт сметы в Excel без показа диалогов.
        
        Returns:
            bool: True если экспорт успешен, False если смета пуста или ошибка.
        """
        if not self.smeta_rows:
            QMessageBox.warning(self, "Ошибка", "Смета пуста.")
            return False
        
        os.makedirs(self.export_folder, exist_ok=True)
        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        filename = f"{self.smeta_title}_{ts}.xlsx"
        path = os.path.join(self.export_folder, filename)
        try:
            # Meta пишется в парном формате: одна строка = работа + один её материал.
            # Это позволяет при импорте восстановить связи работа→материал
            # (нормы расхода хранятся в паре). Работа без материалов — строка с "-".
            # Последний столбец — флаг округления объёма материалов вверх.
            meta_rows = []
            rows = self.smeta_rows
            n = len(rows)
            i = 0
            while i < n:
                row = rows[i]
                name = str(row[1]).strip()
                if is_work(name):
                    work_name = clean_name(name)
                    unit_w = str(row[2]).strip()
                    wp1, wp2 = row[5], row[9]
                    mats = []
                    j = i + 1
                    while j < n and is_material(str(rows[j][1]).strip()):
                        mats.append(rows[j])
                        j += 1
                    if not mats:
                        meta_rows.append([work_name, unit_w, "-", "-", "-", 0, wp1, "-", 0, wp2, 0])
                    else:
                        for m in mats:
                            round_up = 1 if (len(m) > 11 and _meta_flag(m[11])) else 0
                            meta_rows.append([work_name, unit_w, clean_name(m[1]), str(m[2]).strip(),
                                              m[3], m[5], wp1, m[7], m[9], wp2, round_up])
                    i = j
                    continue
                i += 1
            export_smeta_to_excel(
                rows=self.smeta_rows, output_path=path,
                title=self.smeta_title, meta_rows=meta_rows,
                overhead1=self.extra_overhead1, overhead2=self.extra_overhead2,
                lift1=self.extra_lifting1, lift2=self.extra_lifting2,
                trash1=self.extra_trash1, trash2=self.extra_trash2,
                betonopump1=self.extra_betonopump1, betonopump2=self.extra_betonopump2,
            )
            self._status.showMessage(f"Экспорт: {path}")
            self._smeta_unsaved = False
            return True
        except Exception as e:
            QMessageBox.critical(self, "Ошибка экспорта", str(e))
            return False


# ---------------------------------------------------------------------------
# Точка входа
# ---------------------------------------------------------------------------
# Иконка приложения: app.ico (основная), smeta-icon.png (запасной вариант)
ICON_FILES = ("app.ico", "smeta-icon.png")


def _resource_path(name: str) -> str:
    """Возвращает путь к ресурсу.

    При запуске из собранного exe (PyInstaller) ресурсы лежат во временной
    папке ``sys._MEIPASS``; при запуске из исходников — рядом со скриптом.
    """
    base = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
    return os.path.join(base, name)


def _load_app_icon() -> QIcon:
    """Возвращает иконку приложения: app.ico, при отсутствии — smeta-icon.png."""
    for name in ICON_FILES:
        path = _resource_path(name)
        if os.path.exists(path):
            icon = QIcon(path)
            if not icon.isNull():
                return icon
    return QIcon()


def main():
    """Запускает приложение «Сметчик PRO» (версия — в константе APP_VERSION)."""
    setup_logging()
    logger.info("Запуск %s", APP_TITLE)
    # Держим номер версии в README.md в актуальном состоянии (источник — APP_VERSION).
    try:
        sync_readme_version()
    except Exception:
        logger.exception("Синхронизация версии README.md не удалась")
    app = QApplication(sys.argv)
    app.setStyle("Fusion")
    icon = _load_app_icon()
    if not icon.isNull():
        app.setWindowIcon(icon)  # иконка для всех окон и диалогов приложения
    window = SmetaMainWindow()
    if not icon.isNull():
        window.setWindowIcon(icon)
    if window._has_saved_geometry:
        window.show()
    else:
        window.showMaximized()
    sys.exit(app.exec())


if __name__ == "__main__":
    main()

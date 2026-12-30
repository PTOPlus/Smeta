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

from ui.common import (  # noqa: E402  (реэкспорт хелперов для тестов и модулей)
    _cell, _series_value, _item, _parse_number_or_none, _restore_item_text,
    _get_base_dir, _is_dir_writable, _user_suffix,
)
from ui.base import BaseMixin  # noqa: E402
from ui.split_tab import SplitTabMixin  # noqa: E402
from ui.mixins.draft_mixin import DraftMixin  # noqa: E402
from ui.mixins.db_mixin import DbMixin  # noqa: E402
from ui.mixins.io_mixin import IoMixin  # noqa: E402
from ui.mixins.settings_mixin import SettingsMixin  # noqa: E402
from ui.reference_tab import ReferenceTabMixin  # noqa: E402
from ui.mixins.ref_crud_mixin import RefCrudMixin  # noqa: E402
from ui.smeta_tab import SmetaTabMixin  # noqa: E402
from ui.mixins.smeta_edit_mixin import SmetaEditMixin  # noqa: E402


# ---------------------------------------------------------------------------
# Главное окно
# ---------------------------------------------------------------------------
class SmetaMainWindow(
    BaseMixin, SplitTabMixin, ReferenceTabMixin, RefCrudMixin,
    SmetaTabMixin, SmetaEditMixin,
    DraftMixin, DbMixin, IoMixin, SettingsMixin,
    QMainWindow,
):
    """Главное окно приложения «Сметчик PRO».

    Содержит две вкладки — «Составление сметы» и «Справочник», — а также
    работу с базами данных, черновиком, настройками и экспортом/импортом Excel.
    Название окна и версия берутся из константы APP_TITLE.

    Общие свойства и стабы типов вынесены в ``ui.base.BaseMixin``.
    """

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
        if not self._shutdown_split_load():
            QMessageBox.information(
                self, "Загрузка сплит-формы",
                "Не удалось остановить загрузку сплит-формы.\n\n"
                "Дождитесь её завершения (или отмените кнопкой «Отмена» на "
                "вкладке «Сплит-форма (цены)») и повторите выход.")
            if a0 is not None:
                a0.ignore()
            return
        # Останавливаем таймеры, чтобы они не обращались к удалённым виджетам
        self.killTimer(self.datetime_timer)
        poll_timer = getattr(self, "_db_poll_timer", None)
        if poll_timer is not None:
            poll_timer.stop()
        autosave_timer = getattr(self, "_autosave_timer", None)
        if autosave_timer is not None:
            autosave_timer.stop()
        widths_timer = getattr(self, "_column_widths_timer", None)
        if widths_timer is not None:
            widths_timer.stop()
        draft_timer = getattr(self, "_draft_timer", None)
        if draft_timer is not None:
            draft_timer.stop()
        if self._skip_draft_save_on_close:
            self._restore_startup_draft()
        elif getattr(self, "_smeta_locked", False):
            # Смета заблокирована: она относится к другой базе, а файл
            # черновика общий (smeta_draft_<user>.json). Сохранение
            # перезаписало бы черновик текущей базы сметой чужой базы.
            # При этом откат к снимку запуска не делаем: снимок сделан для
            # другой базы и может её черновик испортить.
            logger.warning(
                "Закрытие с заблокированной сметой: черновик не сохранён "
                "(смета относится к другой базе)")
        elif self._autosave_event_enabled("close_window"):
            # Сохраняем при закрытии, если разрешено событие «Закрытие окна»
            # (в режиме «по времени» — всегда, чтобы записать накопленное).
            self._save_draft_now()
        self._skip_draft_save_on_close = False
        # При закрытии пишем ширины колонок немедленно: отложенный таймер
        # не сработает после уничтожения виджета.
        self._save_column_widths_now()
        self._save_window_geometry()
        self._save_settings()
        if self.db_mgr:
            self.db_mgr.flush()
            self.db_mgr.close()
        if a0 is not None:
            a0.accept()

    # =======================================================================
    # Справка
    # =======================================================================
    def _show_about(self):
        """Показывает диалог «О программе» с описанием возможностей приложения."""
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

# -*- coding: utf-8 -*-
"""
constants.py
Константы приложения «Сметчик PRO»: версия, имена файлов, индексы колонок
таблицы сметы, параметры оформления. Вынесены из app.py для удобства
сопровождения и переиспользования в других модулях.
"""

# Название и версия приложения. Единственное место, где задаётся номер версии:
# заголовок окна, диалог «О программе» и другие надписи берут значения отсюда.
APP_NAME = "Сметчик PRO"
APP_VERSION = "5.5.3"
APP_TITLE = f"{APP_NAME} {APP_VERSION}"

DRAFT_FILE = "smeta_draft.json"
WINDOW_SIZE = (1500, 900)
FONT_FAMILY = "Segoe UI"
FONT_SIZE = 10
TABLE_ROW_HEIGHT = 28

# Индексы колонок
COL_NUM = 0
COL_NAME = 1
COL_UNIT = 2
COL_NORM1 = 3
COL_VOL1 = 4
COL_PRICE1 = 5
COL_COST1 = 6
COL_NORM2 = 7
COL_VOL2 = 8
COL_PRICE2 = 9
COL_COST2 = 10

EDITABLE_WORK = {COL_NORM1, COL_VOL1, COL_PRICE1, COL_NORM2, COL_VOL2, COL_PRICE2}
EDITABLE_MAT = {COL_NORM1, COL_PRICE1, COL_NORM2, COL_PRICE2}

# Файл для сохранения ширин колонок
COLUMN_WIDTHS_FILE = "column_widths.json"
SETTINGS_FILE = "settings.json"

# Диапазон коэффициента автоподстановки цены В1 от В2 (диалог настроек
# и загрузка settings.json используют одни и те же границы).
KOEFF_MIN = 0.1
KOEFF_MAX = 3.0

# Ширины колонок таблицы сплит-формы по умолчанию
# (порядок = SplitPriceTableModel.SPLIT_COLUMNS)
SPLIT_DEFAULT_WIDTHS = [150, 520, 70, 130, 140, 150, 90, 300]

# --- Undo/Redo ---
# Лимит размера undo-стека (количество запоминаемых действий) по умолчанию
# и допустимые границы для настройки.
UNDO_LIMIT_DEFAULT = 50
UNDO_LIMIT_MIN = 1
UNDO_LIMIT_MAX = 1000

# --- Автосохранение черновика ---
# Режимы автосохранения:
#  • AUTOSAVE_MODE_EVENTS   — сохранение по выбранным событиям (перечень условий);
#  • AUTOSAVE_MODE_INTERVAL — сохранение по времени, каждые N минут.
AUTOSAVE_MODE_EVENTS = "events"
AUTOSAVE_MODE_INTERVAL = "interval"
AUTOSAVE_MODES = [
    (AUTOSAVE_MODE_EVENTS, "По условиям (перечень событий)"),
    (AUTOSAVE_MODE_INTERVAL, "По времени (каждые N минут)"),
]
AUTOSAVE_INTERVAL_DEFAULT_MIN = 5
AUTOSAVE_INTERVAL_MIN = 1
AUTOSAVE_INTERVAL_MAX = 720

# Условия автосохранения: (ключ, подпись). Порядок — как в диалоге настроек.
AUTOSAVE_EVENTS = [
    ("row_add_delete", "Добавление/удаление строки"),
    ("section_create", "Создание раздела"),
    ("recalc", "Пересчёт и пересборка сметы (в т.ч. по справочнику)"),
    ("cell_edit", "Редактирование ячейки сметы"),
    ("paste_value", "Вставка значения"),
    ("extra_change", "Изменение доп. расходов"),
    ("import_switch", "Импорт из Excel и переключение базы"),
    ("close_window", "Закрытие окна"),
]

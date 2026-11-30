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
APP_VERSION = "5.4.5"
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

# Ширины колонок таблицы сплит-формы по умолчанию
# (порядок = SplitPriceTableModel.SPLIT_COLUMNS)
SPLIT_DEFAULT_WIDTHS = [150, 520, 70, 130, 140, 150, 90, 300]

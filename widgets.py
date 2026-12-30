# -*- coding: utf-8 -*-
"""
widgets.py
Виджеты и модели для таблицы сплит-формы: модель QAbstractTableModel для
QTableView (47k+ строк) и поток фонового чтения сплит-формы.
"""
import math

from PyQt6.QtCore import Qt, QAbstractTableModel, QModelIndex, QThread, pyqtSignal

from split_form import read_split_form


class SplitPriceTableModel(QAbstractTableModel):
    """Табличная модель для справочника цен из сплит-формы.

    Поддерживает 8 колонок: code, name, unit, price_no_vat, price_vat,
    kind, group_code, group_name. Данные хранятся во внутреннем DataFrame,
    сортировка по клику на заголовок выполняется над pandas (sort()), поэтому
    цены сравниваются как числа, а порядок сохраняется при смене фильтра.

    Сортировка на уровне модели, а не QSortFilterProxyModel, выбрана
    намеренно: прокси на каждой сравнительной операции вызывает data(),
    что на 47 тысячах строк занимает десятки секунд вместо миллисекунд.
    """

    SPLIT_COLUMNS = ['code', 'name', 'unit', 'price_no_vat', 'price_vat',
                     'kind', 'group_code', 'group_name']
    HEADERS = ['Код', 'Наименование', 'Ед. изм.', 'Цена без НДС',
               'Цена с НДС 22%', 'Тип', 'Группа', 'Наименование группы']
    # Колонки, которые сортируются как числа (group_code хранится текстом)
    NUMERIC_COLUMNS = {'price_no_vat', 'price_vat', 'group_code'}

    def __init__(self):
        """Создаёт пустую модель."""
        super().__init__()
        self._all = None      # отфильтрованные данные без сортировки
        self._data = None     # отображаемые данные (с учётом сортировки)
        self._values = None   # numpy-представление _data для быстрого доступа в data()
        self._sort_col = -1   # -1 — сортировка не применена
        self._sort_order = Qt.SortOrder.AscendingOrder
        self._sorting = False  # защита от рекурсии при сбросе модели внутри sort()

    def set_data(self, df):
        """Полностью заменяет данные модели и применяет активную сортировку.

        Args:
            df (pd.DataFrame): данные для отображения. Лишние колонки отбрасываются,
                порядок приводится к SPLIT_COLUMNS.
        """
        self.beginResetModel()
        if df is None or len(df) == 0:
            self._all = None
            self._data = None
            self._values = None
        else:
            cols = [c for c in self.SPLIT_COLUMNS if c in df.columns]
            self._all = df[cols].reset_index(drop=True)
            self._data = self._sorted(self._all)
            self._values = None if self._data is None else self._data.to_numpy()
        self.endResetModel()

    def _sorted(self, df):
        """Возвращает DataFrame с применённой текущей сортировкой.

        Args:
            df (pd.DataFrame): исходные (отфильтрованные) данные.

        Returns:
            pd.DataFrame: отсортированные данные; без активной сортировки — исходные.
        """
        import pandas as pd
        if self._sort_col < 0 or self._sort_col >= len(self.SPLIT_COLUMNS) or df.empty:
            return df
        col = self.SPLIT_COLUMNS[self._sort_col]
        if col not in df.columns:
            return df
        ascending = (self._sort_order == Qt.SortOrder.AscendingOrder)
        if col in self.NUMERIC_COLUMNS:
            key = pd.to_numeric(df[col], errors='coerce')
        else:
            key = df[col].astype(str).str.lower()
        # mergesort — устойчивая сортировка: равные значения сохраняют порядок файла
        order = key.sort_values(ascending=ascending, kind='mergesort', na_position='last').index
        return df.loc[order]

    def sort(self, column, order=Qt.SortOrder.AscendingOrder):
        """Сортирует модель по колонке — вызывается QTableView по клику на заголовок.

        Args:
            column (int): номер колонки модели.
            order (Qt.SortOrder): направление сортировки.
        """
        if self._sorting:
            return
        if column < 0 or column >= len(self.SPLIT_COLUMNS):
            return
        self._sort_col = column
        self._sort_order = order
        if self._all is None or self._all.empty:
            return
        self._sorting = True
        try:
            self.beginResetModel()
            self._data = self._sorted(self._all)
            self._values = None if self._data is None else self._data.to_numpy()
            self.endResetModel()
        finally:
            self._sorting = False

    def clear_sort(self):
        """Сбрасывает сортировку — данные отображаются в исходном порядке файла."""
        self._sort_col = -1
        self._sort_order = Qt.SortOrder.AscendingOrder
        if self._all is not None:
            self.beginResetModel()
            self._data = self._all
            self._values = None if self._data is None else self._data.to_numpy()
            self.endResetModel()

    def rowCount(self, parent=QModelIndex()):
        """Возвращает количество строк."""
        if self._data is None:
            return 0
        return len(self._data)

    def columnCount(self, parent=QModelIndex()):
        """Возвращает количество колонок."""
        return len(self.SPLIT_COLUMNS)

    def data(self, index, role=Qt.ItemDataRole.DisplayRole):
        """Возвращает значение ячейки.

        Данные берутся из кэшированного numpy-массива ``_values``: прямой
        вызов ``self._data.iloc[row, col]`` на каждой ячейке при прокрутке
        47k строк даёт тысячи обращений к тяжёлому индекатору pandas за
        секунду. ``_values`` обновляется вместе с ``_data``.

        Args:
            index (QModelIndex): индекс ячейки.
            role: роль данных.

        Returns:
            Значение ячейки при DisplayRole, иначе None.
        """
        if not index.isValid() or self._values is None:
            return None
        if role != Qt.ItemDataRole.DisplayRole:
            return None
        row = index.row()
        col = index.column()
        if row < 0 or col < 0 or row >= self._values.shape[0] or col >= self._values.shape[1]:
            return None
        val = self._values[row, col]
        if isinstance(val, float):
            if math.isnan(val):
                return ""
            return f"{val:.2f}"
        return str(val) if val is not None else ""

    def headerData(self, section, orientation, role=Qt.ItemDataRole.DisplayRole):
        """Возвращает заголовки колонок и номера строк."""
        if role == Qt.ItemDataRole.DisplayRole:
            if orientation == Qt.Orientation.Horizontal:
                return self.HEADERS[section]
            return str(section + 1)
        return None

    def flags(self, index):
        """Возвращает флаги ячеек (только Selectable, не редактируемая)."""
        if not index.isValid():
            return Qt.ItemFlag.NoItemFlags
        return Qt.ItemFlag.ItemIsSelectable | Qt.ItemFlag.ItemIsEnabled

    def record_at(self, row: int):
        """Возвращает словарь-запись отображённой строки модели.

        Args:
            row (int): номер строки в представлении (с учётом сортировки).

        Returns:
            dict | None: запись или None, если строка вне диапазона.
        """
        if self._data is None or row < 0 or row >= len(self._data):
            return None
        return self._data.iloc[row].to_dict()


class SplitFormLoadThread(QThread):
    """Поток чтения сплит-формы без блокировки интерфейса.

    Сигналы:
        ready: отправляется когда чтение завершено.
        error: отправляется при ошибке.
        progress: отправляется каждые PROGRESS_STEP строк.
    """

    PROGRESS_STEP = 2000
    ready = pyqtSignal(list, dict)
    error = pyqtSignal(str)
    progress = pyqtSignal(int, int)

    def __init__(self, path: str, parent=None):
        """Создаёт поток для чтения файла.

        Args:
            path (str): путь к файлу .xlsx.
            parent (QObject, optional): родительский объект. Передавайте
                главное окно, чтобы C++-объект потока владел Python-ссылкой
                и не удалялся преждевременно при обнулении последней ссылки.
        """
        super().__init__(parent)
        self.path = path
        self._cancelled = False

    def run(self):
        """Выполняет чтение сплит-формы."""
        def progress_fn(processed, total):
            """Колбэк прогресса для read_split_form; False прерывает чтение."""
            if self._cancelled:
                return False
            self.progress.emit(processed, total)
            return True

        try:
            records, stats = read_split_form(self.path, progress_fn)
            if self._cancelled:
                stats['cancelled'] = True
            self.ready.emit(records, stats)
        except Exception as e:
            self.error.emit(str(e))

    def cancel(self):
        """Прерывает чтение."""
        self._cancelled = True

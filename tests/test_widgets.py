# -*- coding: utf-8 -*-
"""Модульные тесты Qt-виджетов из widgets.py (SplitPriceTableModel, SplitFormLoadThread)."""
import math
import os

import pandas as pd
import pytest
from PyQt6.QtCore import QModelIndex, Qt

from widgets import SplitPriceTableModel, SplitFormLoadThread


def _make_df(n=3):
    """Создаёт DataFrame со всеми колонками сплит-формы и числовыми ценами."""
    return pd.DataFrame({
        'code': [f'101-{i}-1' for i in range(n)],
        'name': [f'Ресурс {i}' for i in range(n)],
        'unit': ['шт'] * n,
        'price_no_vat': [10.5 + i for i in range(n)],
        'price_vat': [12.81 + i for i in range(n)],
        'kind': ['материал'] * n,
        'group_code': (['511', '9', '100'] * ((n + 2) // 3))[:n],
        'group_name': (['Группа А', 'Группа Б', 'Группа В'] * ((n + 2) // 3))[:n],
    })


def _cell(model, row, col, role=Qt.ItemDataRole.DisplayRole):
    """Возвращает данные ячейки модели по позиции (без ручного построения индексов)."""
    return model.index(row, col).data(role)


class TestModelBasics:
    def test_empty_model(self):
        """Пустая модель: 0 строк, фиксированное число колонок, пустые данные ячеек."""
        m = SplitPriceTableModel()
        assert m.rowCount() == 0
        assert m.columnCount() == len(SplitPriceTableModel.SPLIT_COLUMNS)
        assert m.data(QModelIndex()) is None

    def test_set_none_clears(self):
        """set_data(None) сбрасывает модель до пустой."""
        m = SplitPriceTableModel()
        m.set_data(_make_df())
        m.set_data(None)
        assert m.rowCount() == 0
        assert m.record_at(0) is None

    def test_set_data_rows_and_cells(self):
        """Загрузка DataFrame даёт строки и отображаемые значения ячеек."""
        m = SplitPriceTableModel()
        m.set_data(_make_df(3))
        assert m.rowCount() == 3
        assert _cell(m, 0, 0) == '101-0-1'
        # Числа форматируются с двумя знаками после запятой
        assert _cell(m, 0, 3) == '10.50'

    def test_extra_columns_dropped(self):
        """Лишние колонки исходного DataFrame отбрасываются, порядок — SPLIT_COLUMNS."""
        df = _make_df(2)
        df['extra'] = [1, 2]
        m = SplitPriceTableModel()
        m.set_data(df)
        assert list(m._all.columns) == m.SPLIT_COLUMNS

    def test_nan_float_displayed_as_empty(self):
        """NaN в числовой колонке отображается как пустая строка, а не 'nan'."""
        df = _make_df(2)
        df.loc[0, 'price_no_vat'] = float('nan')
        m = SplitPriceTableModel()
        m.set_data(df)
        assert _cell(m, 0, 3) == ''
        assert _cell(m, 1, 3) == '11.50'

    def test_non_display_role_returns_none(self):
        """Роли кроме DisplayRole не должны возвращать значение."""
        m = SplitPriceTableModel()
        m.set_data(_make_df(1))
        assert _cell(m, 0, 0, Qt.ItemDataRole.EditRole) is None

    def test_out_of_range_index(self):
        """Индекс вне диапазона возвращает None вместо падения."""
        m = SplitPriceTableModel()
        m.set_data(_make_df(2))
        idx = m.createIndex(99, 0)
        assert m.data(idx) is None


class TestHeadersAndFlags:
    def test_horizontal_headers(self):
        m = SplitPriceTableModel()
        for i, header in enumerate(SplitPriceTableModel.HEADERS):
            got = m.headerData(i, Qt.Orientation.Horizontal, Qt.ItemDataRole.DisplayRole)
            assert got == header

    def test_vertical_headers_are_one_based(self):
        """Номера строк в вертикальном заголовке — с единицы."""
        m = SplitPriceTableModel()
        m.set_data(_make_df(3))
        got = m.headerData(0, Qt.Orientation.Vertical, Qt.ItemDataRole.DisplayRole)
        assert got == '1'
        got_last = m.headerData(2, Qt.Orientation.Vertical, Qt.ItemDataRole.DisplayRole)
        assert got_last == '3'

    def test_flags_readonly_selectable(self):
        """Ячейки доступны для выбора, но не для редактирования."""
        m = SplitPriceTableModel()
        m.set_data(_make_df(1))
        flags = m.flags(m.index(0, 0))
        assert flags & Qt.ItemFlag.ItemIsSelectable
        assert flags & Qt.ItemFlag.ItemIsEnabled
        assert not (flags & Qt.ItemFlag.ItemIsEditable)

    def test_flags_invalid_index(self):
        m = SplitPriceTableModel()
        assert m.flags(QModelIndex()) == Qt.ItemFlag.NoItemFlags


class TestSorting:
    def test_numeric_sort_ascending_descending(self):
        """Числовая сортировка сравнивает цены как числа, а не как строки."""
        m = SplitPriceTableModel()
        m.set_data(_make_df(3))  # price_no_vat: 10.5, 11.5, 12.5
        col = m.SPLIT_COLUMNS.index('price_no_vat')
        m.sort(col, Qt.SortOrder.DescendingOrder)
        assert [_cell(m, r, 0) for r in range(3)] == ['101-2-1', '101-1-1', '101-0-1']
        m.sort(col, Qt.SortOrder.AscendingOrder)
        assert [_cell(m, r, 0) for r in range(3)] == ['101-0-1', '101-1-1', '101-2-1']

    def test_group_code_sorted_numerically_not_lexicographically(self):
        """group_code ('511','9','100') сортируется численно: 9 < 100 < 511."""
        m = SplitPriceTableModel()
        m.set_data(_make_df(3))
        col = m.SPLIT_COLUMNS.index('group_code')
        m.sort(col, Qt.SortOrder.AscendingOrder)
        assert [_cell(m, r, col) for r in range(3)] == ['9', '100', '511']

    def test_text_sort_case_insensitive(self):
        """Текстовые колонки сортируются без учёта регистра."""
        df = _make_df(3)
        df['name'] = ['бета', 'Альфа', 'гамма']
        m = SplitPriceTableModel()
        m.set_data(df)
        col = m.SPLIT_COLUMNS.index('name')
        m.sort(col, Qt.SortOrder.AscendingOrder)
        names = [_cell(m, r, col) for r in range(3)]
        # Регистронезависимый порядок соблюдается (в отличие от plain-unicode
        # сортировки, где 'Альфа' ушла бы в конец из-за заглавной буквы).
        # Сравниваем строчные копии: регистр символов модель сохраняет как есть.
        lowered = [n.lower() for n in names]
        assert lowered == sorted(lowered)
        assert lowered[0] == 'альфа'

    def test_sort_persists_after_new_data(self):
        """Активная сортировка применяется к новым данным при set_data."""
        m = SplitPriceTableModel()
        m.set_data(_make_df(3))
        col = m.SPLIT_COLUMNS.index('price_no_vat')
        m.sort(col, Qt.SortOrder.DescendingOrder)
        m.set_data(_make_df(3))
        assert _cell(m, 0, col) == '12.50'

    def test_clear_sort_restores_file_order(self):
        m = SplitPriceTableModel()
        m.set_data(_make_df(3))
        col = m.SPLIT_COLUMNS.index('price_no_vat')
        m.sort(col, Qt.SortOrder.DescendingOrder)
        m.clear_sort()
        assert [_cell(m, r, 0) for r in range(3)] == ['101-0-1', '101-1-1', '101-2-1']

    def test_invalid_column_ignored(self):
        """Сортировка по несуществующей колонке не меняет порядок и не падает."""
        m = SplitPriceTableModel()
        m.set_data(_make_df(2))
        m.sort(-1)
        m.sort(len(m.SPLIT_COLUMNS) + 5)
        assert _cell(m, 0, 0) == '101-0-1'

    def test_sort_empty_model(self):
        """Сортировка пустой модели безопасна."""
        m = SplitPriceTableModel()
        m.sort(0)
        assert m.rowCount() == 0

    def test_record_at_follows_view_order(self):
        """record_at возвращает запись строки представления (после сортировки)."""
        m = SplitPriceTableModel()
        m.set_data(_make_df(3))
        col = m.SPLIT_COLUMNS.index('price_no_vat')
        m.sort(col, Qt.SortOrder.DescendingOrder)
        rec = m.record_at(0)
        assert rec['code'] == '101-2-1'
        assert math.isclose(rec['price_no_vat'], 12.5)
        assert m.record_at(-1) is None
        assert m.record_at(3) is None


class TestLoadThread:
    def test_cancel_sets_flag(self):
        """cancel() выставляет внутренний флаг отмены (поток не запускается)."""
        t = SplitFormLoadThread('/nonexistent.xlsx')
        assert t._cancelled is False
        t.cancel()
        assert t._cancelled is True

    def test_run_emits_error_for_missing_file(self, qtbot):
        """run() при отсутствующем файле эмитит сигнал error (без запуска потока)."""
        t = SplitFormLoadThread(os.path.join(os.sep, 'nonexistent_split_file.xlsx'))
        with qtbot.waitSignal(t.error, timeout=5000):
            t.run()

    def test_run_emits_ready_with_records(self, qtbot, tmp_path):
        """run() на корректном файле эмитит ready со списком записей и статистикой."""
        from test_split_form import _make_split_form

        path = str(tmp_path / 'split.xlsx')
        _make_split_form(path, [['101-1-1', 'Кирпич', 'шт', 10.0, 12.2, '511', 'Группа', 13.0, 1.1]])
        t = SplitFormLoadThread(path)
        with qtbot.waitSignal(t.ready, timeout=10000) as blocker:
            t.run()
        records, stats = blocker.args
        assert isinstance(records, list) and len(records) == 1
        assert isinstance(stats, dict)
        assert records[0]['code'] == '101-1-1'

    def test_cancelled_thread_marks_stats(self, qtbot, tmp_path, monkeypatch):
        """Если чтение отменено, в stats появляется флаг cancelled."""
        import split_form
        from test_split_form import _make_split_form

        path = str(tmp_path / 'split.xlsx')
        _make_split_form(path, [['101-1-1', 'Кирпич', 'шт', 10.0, 12.2, '511', 'Группа', 13.0, 1.1]])
        t = SplitFormLoadThread(path)

        real_read = split_form.read_split_form

        def fake_read(p, progress=None):
            t.cancel()  # отмена во время чтения
            return real_read(p, progress)

        monkeypatch.setattr('widgets.read_split_form', fake_read)
        with qtbot.waitSignal(t.ready, timeout=10000) as blocker:
            t.run()
        _, stats = blocker.args
        assert stats.get('cancelled') is True

    def test_progress_signal_emits(self, tmp_path, monkeypatch):
        """run() передаёт в read_split_form колбэк прогресса, который эмитит сигнал progress."""
        import split_form
        from test_split_form import _make_split_form

        path = str(tmp_path / 'split.xlsx')
        rows = [[f'101-{i}-1', f'Ресурс {i}', 'шт', 10.0, 12.2, '511', 'Группа', 13.0, 1.1]
                for i in range(10)]
        _make_split_form(path, rows)

        captured = {}

        def fake_read(p, progress=None):
            captured['progress'] = progress
            return split_form.read_split_form(p, progress)

        monkeypatch.setattr('widgets.read_split_form', fake_read)
        t = SplitFormLoadThread(path)
        received = []
        t.progress.connect(lambda done, total: received.append((done, total)))
        t.run()

        # run() обязан передать вызываемый колбэк прогресса
        assert callable(captured.get('progress'))
        # run() сам эмитит финальный progress(total, total) — сбрасываем,
        # чтобы проверить ручной вызов колбэка изолированно.
        received.clear()
        # Колбэк эмитит сигнал progress и возвращает True (не отменён)
        assert captured['progress'](100, 1000) is True
        assert received == [(100, 1000)]
        # После отмены колбэк возвращает False и больше не эмитит
        t.cancel()
        assert captured['progress'](200, 1000) is False
        assert received == [(100, 1000)]

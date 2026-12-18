# -*- coding: utf-8 -*-
"""Тесты разбора сплит-формы ФГИС ЦС (split_form.py)."""
import openpyxl

import split_form as sf


def _make_split_form(path, rows):
    """Создаёт минимальный файл сплит-формы с заданными строками данных."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Сплид-форма"
    ws.append([
        "Код ресурса",
        "Наименование строительного ресурса",
        "Единица измерения",
        "Отпускная цена",
        "Сметная цена на 01.01.2022",
        "Номер группы",
        "Наименование группы",
        "Сметная цена в текущем уровне цен",
        "Индекс изменения сметной стоимости",
    ])
    for row in rows:
        ws.append(row)
    wb.save(str(path))


class TestNum:
    def test_nan_string_returns_none(self):
        # Calamine/openpyxl отдают «NaN» строкой — она не должна становиться ценой.
        assert sf._num("NaN") is None
        assert sf._num("nan") is None
        assert sf._num("None") is None

    def test_nan_float_returns_none(self):
        assert sf._num(float("nan")) is None

    def test_dash_and_empty(self):
        assert sf._num("-") is None
        assert sf._num("") is None
        assert sf._num(None) is None

    def test_numbers(self):
        assert sf._num("1 234,56") == 1234.56
        assert sf._num(7) == 7.0
        assert sf._num(True) is None


class TestClassify:
    def test_machine_by_code(self):
        assert sf.classify("91.01.01", "маш.-ч") == sf.KIND_MACHINE

    def test_machine_by_unit(self):
        assert sf.classify("05.1.01", "маш.-ч") == sf.KIND_MACHINE

    def test_material(self):
        assert sf.classify("05.1.01", "шт") == sf.KIND_MATERIAL


class TestReadSplitForm:
    def test_transport_with_space_is_skipped(self, tmp_path):
        # «1 т груза» (с пробелом) — тот же тариф на перевозку, что и «1т груза».
        path = tmp_path / "split.xlsx"
        _make_split_form(path, [
            ["1т груза", "Перевозка грузов", "1 т груза", None, 100.0, "1", "Г", None, None],
            ["05.1.01", "Кирпич", "шт", None, 10.0, "1", "Г", 12.0, None],
        ])
        records, stats = sf.read_split_form(str(path))
        assert [r["code"] for r in records] == ["05.1.01"]
        assert stats["transport"] == 1
        assert stats["imported"] == 1

    def test_nan_price_row_is_skipped(self, tmp_path):
        # Цена «NaN» не должна попадать в справочник как nan.
        path = tmp_path / "split_nan.xlsx"
        _make_split_form(path, [
            ["05.1.02", "Плитка", "м2", None, None, "1", "Г", "NaN", None],
        ])
        records, stats = sf.read_split_form(str(path))
        assert records == []
        assert stats["no_price"] == 1

    def test_price_from_2022_and_index(self, tmp_path):
        path = tmp_path / "split_index.xlsx"
        _make_split_form(path, [
            ["05.1.03", "Бетон", "м3", None, 100.0, "1", "Г", None, 1.5],
        ])
        records, stats = sf.read_split_form(str(path))
        assert len(records) == 1
        assert records[0]["price_no_vat"] == 150.0
        assert records[0]["price_vat"] == round(150.0 * sf.VAT_KOEFF, 2)

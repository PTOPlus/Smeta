# -*- coding: utf-8 -*-
"""Тесты чистых функций ядра расчётов (smeta_core.py)."""
import math

import smeta_core as core
from constants import KOEFF_MIN, KOEFF_MAX


class TestToFloat:
    def test_plain_numbers(self):
        assert core.to_float(5) == 5.0
        assert core.to_float(5.5) == 5.5

    def test_string_with_comma(self):
        assert core.to_float("1,25") == 1.25

    def test_string_with_nbsp_and_spaces(self):
        assert core.to_float("1\xa0000") == 1000.0
        assert core.to_float("1 000") == 1000.0

    def test_empty_and_tokens(self):
        assert core.to_float(None) == 0.0
        assert core.to_float("") == 0.0
        assert core.to_float("-") == 0.0
        assert core.to_float("nan") == 0.0
        assert core.to_float(float("nan")) == 0.0

    def test_default(self):
        assert core.to_float("abc", default=-1.0) == -1.0


class TestApplyPriceKoeff:
    def test_substitutes_when_p1_empty(self):
        assert core.apply_price_koeff(0, 100, 1.2) == 120.0

    def test_keeps_p1_when_present(self):
        assert core.apply_price_koeff(50, 100, 1.2) == 50.0

    def test_no_p2_keeps_zero(self):
        assert core.apply_price_koeff(0, 0, 1.2) == 0.0


class TestClampKoeff:
    def test_within_range(self):
        assert core.clamp_koeff(1.5) == 1.5

    def test_clamps_high(self):
        assert core.clamp_koeff(99.0) == KOEFF_MAX

    def test_clamps_low(self):
        assert core.clamp_koeff(0.0) == KOEFF_MIN
        assert core.clamp_koeff(-5.0) == KOEFF_MIN

    def test_non_numeric_returns_default(self):
        assert core.clamp_koeff("abc") == 1.0
        assert core.clamp_koeff(None) == 1.0
        assert core.clamp_koeff(None, default=2.0) == 2.0

    def test_string_number(self):
        assert core.clamp_koeff("1.25") == 1.25


class TestRowPredicates:
    def test_is_section(self):
        assert core.is_section("РАЗДЕЛ: Кровля")
        assert not core.is_section("Работа: Кровля")

    def test_is_work(self):
        assert core.is_work("Работа: Кровля")
        assert not core.is_work("> Материал")

    def test_is_total(self):
        assert core.is_total("ИТОГО ПО УЗЛУ: Кровля")
        assert not core.is_total("Работа: Кровля")

    def test_is_material(self):
        assert core.is_material("    > Техноэласт")
        assert not core.is_material("Работа: Кровля")

    def test_clean_name(self):
        assert core.clean_name("Работа: Кровля") == "Кровля"
        assert core.clean_name("    > Техноэласт") == "Техноэласт"


def _make_work_row(name, vol, price1=100.0, price2=90.0, num=1):
    return (num, f"Работа: {name}", "м2", "-", vol, price1, round(vol * price1, 2),
            "-", vol, price2, round(vol * price2, 2))


def _make_material_row(name, norm1, price1, norm2, price2, qty1, qty2,
                       cost1, cost2, round_up=False):
    return ("", f"    > {name}", "шт", norm1, qty1, price1, cost1,
            norm2, qty2, price2, cost2, round_up)


class TestRebuildSmeta:
    def test_recomputes_material_volume_from_work_volume(self):
        # Работа объёмом 10, материал с нормой 2 → объём 20
        rows = [
            _make_work_row("Кровля", 10),
            _make_material_row("Мат", 2, 5, 2, 4, 20, 20, 100, 80),
        ]
        out = core.rebuild_smeta(rows)
        mat = [r for r in out if core.is_material(str(r[1]))][0]
        assert mat[4] == 20  # объём В1 = норма * объём работы
        assert mat[8] == 20
        assert mat[6] == 100  # 20 * 5
        assert mat[10] == 80

    def test_recomputes_material_volume_when_work_volume_changed(self):
        # Меняем объём работы 10 -> 50: материал с нормой 2 должен дать 100
        rows = [
            _make_work_row("Кровля", 50),
            _make_material_row("Мат", 2, 5, 2, 4, 20, 20, 100, 80),
        ]
        out = core.rebuild_smeta(rows)
        mat = [r for r in out if core.is_material(str(r[1]))][0]
        assert mat[4] == 100
        assert mat[8] == 100

    def test_round_up_material_volume(self):
        rows = [
            _make_work_row("Кровля", 3),
            _make_material_row("Мат", 1.5, 10, 1.5, 10, 0, 0, 0, 0, round_up=True),
        ]
        out = core.rebuild_smeta(rows)
        mat = [r for r in out if core.is_material(str(r[1]))][0]
        assert mat[4] == math.ceil(1.5 * 3) == 5

    def test_total_row_added_after_work(self):
        rows = [
            _make_work_row("Кровля", 10, price1=100, price2=90),
            _make_material_row("Мат", 2, 5, 2, 4, 20, 20, 100, 80),
        ]
        out = core.rebuild_smeta(rows)
        totals = [r for r in out if core.is_total(str(r[1]))]
        assert len(totals) == 1
        # Итог = работа (10*100) + материалы (20*5) = 1000 + 100
        assert totals[0][6] == 1100
        assert totals[0][10] == 900 + 80  # 10*90 + 20*4

    def test_keeps_sections(self):
        rows = [
            (0, "РАЗДЕЛ: Кровля", "", "", "", "", "", "", "", "", ""),
            _make_work_row("Укладка", 5),
        ]
        out = core.rebuild_smeta(rows)
        assert any(core.is_section(str(r[1])) for r in out)

    def test_short_work_row_does_not_crash(self):
        # Строка работы из Excel с урезанной структурой (< 11 колонок)
        # не должна ронять пересборку (пункт 9 — защита от IndexError).
        rows = [
            (1, "Работа: Кровля", "м2", "-", 10.0, 100.0, 1000.0),
        ]
        out = core.rebuild_smeta(rows)
        assert any(core.is_work(str(r[1])) for r in out)

    def test_short_material_row_does_not_crash(self):
        # Материал с коротким кортежем — тоже не должен ронять пересборку.
        rows = [
            _make_work_row("Кровля", 10),
            ("", "    > Мат", "шт", 2, 20, 5, 100),
        ]
        out = core.rebuild_smeta(rows)
        assert any(core.is_material(str(r[1])) for r in out)

    def test_material_after_section_does_not_inherit_work_volume(self):
        # Материал после раздела не должен наследовать объём последней работы
        # предыдущего раздела: work_vol сбрасывается на разделе.
        rows = [
            _make_work_row("Кровля", 10),
            (0, "РАЗДЕЛ: Стены", "", "", "", "", "", "", "", "", ""),
            _make_material_row("Мат", 2, 5, 2, 4, 0, 0, 0, 0),
        ]
        out = core.rebuild_smeta(rows)
        mat = [r for r in out if core.is_material(str(r[1]))][0]
        # work_vol = 1.0 → объём = 2 * 1 = 2, а не 2 * 10 = 20
        assert mat[4] == 2
        assert mat[8] == 2


class TestParseExportedSheet:
    def _header(self):
        return ["№ п/п", "Наименование", "Ед. изм.", "Норма", "Объём",
                "Цена", "Стоимость", "Норма", "Объём", "Цена", "Стоимость"]

    def test_volume_with_comma(self):
        # Объём «12,5» с запятой не должен обнуляться (пункт 11).
        values = [
            self._header(),
            [1, "Гидроизоляция", "м2", "-", "12,5", 100, 1250, "-", "12,5", 90, 1125],
        ]
        parsed = core.parse_exported_sheet(values)
        works = [s for s in parsed["sequence"] if s[0] == "work"]
        assert works[0][2] == 12.5

    def test_non_numeric_volume_no_crash(self):
        values = [
            self._header(),
            [1, "Гидроизоляция", "м2", "-", "договорная", 100, 1250, "-", 1, 90, 1125],
        ]
        parsed = core.parse_exported_sheet(values)
        works = [s for s in parsed["sequence"] if s[0] == "work"]
        assert works[0][2] == 0.0

    def test_numbered_work_with_overhead_name_is_work(self):
        # Пронумерованная работа «Накладные расходы на доставку» не должна
        # перехватываться эвристикой доп. расходов.
        values = [
            self._header(),
            [1, "Накладные расходы на доставку", "м2", "-", 5, 100, 500,
             "-", 5, 90, 450],
        ]
        parsed = core.parse_exported_sheet(values)
        works = [s for s in parsed["sequence"] if s[0] == "work"]
        assert len(works) == 1
        assert works[0][1] == "Накладные расходы на доставку"
        assert parsed["overhead"] == (0.0, 0.0)

    def test_summary_row_without_number_is_overhead(self):
        # Сводная строка без номера в col A — по-прежнему накладные расходы.
        values = [
            self._header(),
            [None, "Накладные и транспортные расходы", "", "", "", "",
             1000, "", "", "", 900],
        ]
        parsed = core.parse_exported_sheet(values)
        assert parsed["overhead"] == (1000.0, 900.0)
        assert not [s for s in parsed["sequence"] if s[0] == "work"]


class TestExportImportRoundtrip:
    """Экспорт → импорт сохраняет стоимости (пункт 12).

    xlsxwriter не вычисляет формулы; если не передавать value, импорт через
    openpyxl(data_only=True) читает нули.
    """

    def test_work_cost_survives_roundtrip(self, tmp_path):
        import openpyxl
        rows = [
            _make_work_row("Кровля", 10, price1=100, price2=90),
            _make_material_row("Мат", 2, 5, 2, 4, 20, 20, 100, 80),
        ]
        rows = core.rebuild_smeta(rows)
        path = str(tmp_path / "rt.xlsx")
        core.export_smeta_to_excel(rows, path, title="Тест",
                                   overhead1=100.0, overhead2=90.0)

        wb = openpyxl.load_workbook(path, data_only=True)
        values = [list(r) for r in wb["Смета"].iter_rows(values_only=True)]
        # Стоимость работы (колонка 6) должна быть 1100, а не 0.
        work_costs = [r[6] for r in values
                      if r and len(r) > 6 and r[1]
                      and "Кровля" in str(r[1]) and "ИТОГО" not in str(r[1])
                      and not str(r[1]).startswith(">")]
        assert any(abs(c - 1100.0) < 1e-6 for c in work_costs)
        # Надкладные читаются из доп. расходов.
        parsed = core.parse_exported_sheet(values)
        assert parsed["overhead"] == (100.0, 90.0)


class TestComputeGrandTotals:
    def test_sums_totals(self):
        rows = [
            ("", "ИТОГО ПО УЗЛУ: A", "", "", "", "Сумма:", 100, "", "", "Сумма:", 90),
            ("", "ИТОГО ПО УЗЛУ: B", "", "", "", "Сумма:", 50, "", "", "Сумма:", 40),
        ]
        t1, t2 = core.compute_grand_totals(rows)
        assert t1 == 150
        assert t2 == 130

    def test_empty(self):
        assert core.compute_grand_totals([]) == (0, 0)


class TestRoundUpFlag:
    """Флаг округления объёма: строка "0" не должна включать ROUNDUP."""

    def test_string_zero_disables_round_up(self):
        rows = [
            _make_work_row("Кровля", 3),
            _make_material_row("Мат", 1.5, 10, 1.5, 10, 0, 0, 0, 0, round_up="0"),
        ]
        out = core.rebuild_smeta(rows)
        mat = [r for r in out if core.is_material(str(r[1]))][0]
        # 1.5 * 3 = 4.5 — без округления вверх
        assert mat[4] == 4.5
        assert mat[8] == 4.5

    def test_string_one_enables_round_up(self):
        rows = [
            _make_work_row("Кровля", 3),
            _make_material_row("Мат", 1.5, 10, 1.5, 10, 0, 0, 0, 0, round_up="1"),
        ]
        out = core.rebuild_smeta(rows)
        mat = [r for r in out if core.is_material(str(r[1]))][0]
        assert mat[4] == math.ceil(1.5 * 3) == 5

    def test_export_without_roundup_for_string_zero(self, tmp_path):
        # Экспорт не должен писать формулу ROUNDUP для строкового "0".
        import openpyxl
        rows = core.rebuild_smeta([
            _make_work_row("Кровля", 3),
            _make_material_row("Мат", 1.5, 10, 1.5, 10, 0, 0, 0, 0, round_up="0"),
        ])
        path = str(tmp_path / "no_roundup.xlsx")
        core.export_smeta_to_excel(rows, path, title="Тест")
        wb = openpyxl.load_workbook(path)
        formulas = [str(c.value) for row in wb["Смета"].iter_rows() for c in row
                    if isinstance(c.value, str) and c.value.startswith("=")]
        assert not any("ROUNDUP" in f for f in formulas)

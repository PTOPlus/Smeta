# -*- coding: utf-8 -*-
"""Тесты чистых функций ядра расчётов (smeta_core.py)."""
import math

import pytest

import smeta_core as core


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

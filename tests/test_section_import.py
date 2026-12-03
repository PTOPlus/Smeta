# -*- coding: utf-8 -*-
"""Тесты: разделы корректно переживают экспорт → импорт."""
import os
import sys
import tempfile

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import openpyxl

import smeta_core as core


def _read_back(path):
    wb = openpyxl.load_workbook(path, data_only=True)
    return [list(r) for r in wb["Смета"].iter_rows(values_only=True)]


class TestSectionRoundtrip:
    """Экспорт → импорт сохраняет разделы."""

    def test_sections_survive_roundtrip(self, tmp_path):
        rows = [
            (0, "РАЗДЕЛ: Кровля", "", "", "", "", "", "", "", "", ""),
            (1, "Работа: Гидроизоляция", "м2", "-", 10, 100, 1000, "-", 10, 90, 900),
            ("", "    > Техноэласт", "м2", 1.2, 12, 50, 600, 1.2, 12, 45, 540, False),
            (0, "РАЗДЕЛ: Фасад", "", "", "", "", "", "", "", "", ""),
            (2, "Работа: Окрашивание", "м2", "-", 20, 80, 1600, "-", 20, 70, 1400),
        ]
        rows = core.rebuild_smeta(rows)
        path = str(tmp_path / "sections.xlsx")
        core.export_smeta_to_excel(rows, path, title="Тест разделов")

        parsed = core.parse_exported_sheet(_read_back(path))
        sections = [s for s in parsed["sequence"] if s[0] == "section"]
        works = [s for s in parsed["sequence"] if s[0] == "work"]
        assert len(sections) == 2
        assert len(works) == 2
        assert sections[0][1] == "Кровля"
        assert sections[1][1] == "Фасад"

    def test_short_name_in_col_a(self):
        """Раздел в col A с названием <= 5 символов (merge_range)."""
        header = ["№ п/п", "Наименование работ и затрат", "Ед. изм.",
                  "Норма расхода", "Объём", "Цена за ед., руб.", "Сметная стоимость, руб.",
                  "Норма расхода", "Объём", "Цена за ед., руб.", "Сметная стоимость, руб."]
        values = [
            ["Тест"] + [None] * 10,
            [None] * 11,
            header,
            ["Полы", None, None, None, None, None, None, None, None, None, None],
            [1, "Стяжка", "м2", None, 10, 100, 1000, None, 10, 90, 900],
        ]
        parsed = core.parse_exported_sheet(values)
        sections = [s for s in parsed["sequence"] if s[0] == "section"]
        assert len(sections) == 1
        assert sections[0][1] == "Полы"

    def test_section_in_col_b_no_prefix(self):
        """Раздел в col B без префикса, col A пустая — должен распознаваться."""
        header = ["№ п/п", "Наименование работ и затрат", "Ед. изм.",
                  "Норма расхода", "Объём", "Цена за ед., руб.", "Сметная стоимость, руб.",
                  "Норма расхода", "Объём", "Цена за ед., руб.", "Сметная стоимость, руб."]
        values = [
            ["Тест"] + [None] * 10,
            [None] * 11,
            header,
            [None, "Кровля", None, None, None, None, None, None, None, None, None],
            [1, "Гидроизоляция", "м2", None, 10, 100, 1000, None, 10, 90, 900],
            [None, "Фасад", None, None, None, None, None, None, None, None, None],
            [2, "Окрашивание", "м2", None, 20, 80, 1600, None, 20, 70, 1400],
        ]
        parsed = core.parse_exported_sheet(values)
        sections = [s for s in parsed["sequence"] if s[0] == "section"]
        works = [s for s in parsed["sequence"] if s[0] == "work"]
        assert len(sections) == 2
        assert len(works) == 2

    def test_import_builds_smeta_rows_with_sections(self, tmp_path):
        """При импорте строки разделов добавляются в smeta_rows (баг)."""
        rows = [
            (0, "РАЗДЕЛ: Кровля", "", "", "", "", "", "", "", "", ""),
            (1, "Работа: Гидроизоляция", "м2", "-", 10, 100, 1000, "-", 10, 90, 900),
            (0, "РАЗДЕЛ: Фасад", "", "", "", "", "", "", "", "", ""),
            (2, "Работа: Окрашивание", "м2", "-", 20, 80, 1600, "-", 20, 70, 1400),
        ]
        rows = core.rebuild_smeta(rows)
        path = str(tmp_path / "sec.xlsx")
        core.export_smeta_to_excel(rows, path, title="Импорт разделов")

        parsed = core.parse_exported_sheet(_read_back(path))

        # Имитируем логику _import_from_excel: sequence → smeta_rows
        smeta_rows = []
        for item in parsed["sequence"]:
            if item[0] == "section":
                section_row = ("", f"{core.SECTION_PREFIX}{item[1]}", "", "", "", "", "", "", "", "", "")
                smeta_rows.append(section_row)
            elif item[0] == "work":
                smeta_rows.append((len(smeta_rows) + 1, f"{core.WORK_PREFIX}{item[1]}",
                                   "м2", "-", item[2], 0, 0, "-", item[2], 0, 0))

        smeta_rows = core.rebuild_smeta(smeta_rows)
        found_sections = [r for r in smeta_rows if core.is_section(str(r[1]))]
        assert len(found_sections) == 2


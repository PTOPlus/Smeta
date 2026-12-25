# -*- coding: utf-8 -*-
"""Модульные тесты Qt-диалогов из dialogs.py (SectionDialog, SettingsDialog, NewDatabaseDialog)."""
import pytest
from PyQt6.QtWidgets import QMessageBox

from constants import (
    AUTOSAVE_MODE_EVENTS, AUTOSAVE_MODE_INTERVAL, AUTOSAVE_EVENTS,
    UNDO_LIMIT_DEFAULT,
)
from dialogs import SectionDialog, SettingsDialog, NewDatabaseDialog


class TestSectionDialog:
    def test_initial_list(self, qtbot):
        """Диалог копирует переданный список и отображает его в таблице."""
        d = SectionDialog(['Раздел 1', 'Раздел 2'])
        qtbot.addWidget(d)
        assert d.get_sections() == ['Раздел 1', 'Раздел 2']
        assert d.list_widget.rowCount() == 2
        # Нумерация в колонке «№» — с единицы
        assert d.list_widget.item(1, 0).text() == '2'
        assert d.list_widget.item(1, 1).text() == 'Раздел 2'

    def test_source_list_not_mutated(self, qtbot):
        """Исходный список разделов не изменяется диалогом."""
        source = ['A', 'B']
        d = SectionDialog(source)
        qtbot.addWidget(d)
        d.name_edit.setText('C')
        d._add_section()
        assert source == ['A', 'B']
        assert d.get_sections() == ['A', 'B', 'C']

    def test_add_section(self, qtbot):
        """Добавление раздела из поля ввода обновляет список и очищает поле."""
        d = SectionDialog([])
        qtbot.addWidget(d)
        d.name_edit.setText('  Новый раздел  ')
        d._add_section()
        assert d.get_sections() == ['Новый раздел']
        assert d.name_edit.text() == ''
        assert d.list_widget.rowCount() == 1

    def test_add_empty_ignored(self, qtbot):
        """Пустое или пробельное название не добавляется."""
        d = SectionDialog([])
        qtbot.addWidget(d)
        d.name_edit.setText('   ')
        d._add_section()
        assert d.get_sections() == []

    def test_add_duplicate_warns(self, qtbot, monkeypatch):
        """Дубликат отклоняется с предупреждением QMessageBox.warning."""
        called = {}

        def fake_warning(parent, title, text):
            called['title'] = title
            called['text'] = text

        monkeypatch.setattr(QMessageBox, 'warning', staticmethod(fake_warning))
        d = SectionDialog(['Существующий'])
        qtbot.addWidget(d)
        d.name_edit.setText('Существующий')
        d._add_section()
        assert d.get_sections() == ['Существующий']
        assert called.get('text') == 'Раздел уже существует.'

    def test_remove_selected(self, qtbot):
        """Удаление выделяет строку таблицы и убирает раздел из списка."""
        d = SectionDialog(['A', 'B', 'C'])
        qtbot.addWidget(d)
        d.list_widget.selectRow(1)
        d._remove_selected()
        assert d.get_sections() == ['A', 'C']
        assert d.list_widget.rowCount() == 2

    def test_remove_without_selection(self, qtbot):
        """Без выделения удаление — no-op."""
        d = SectionDialog(['A'])
        qtbot.addWidget(d)
        d._remove_selected()
        assert d.get_sections() == ['A']

    def test_added_removed_diffs(self, qtbot):
        """get_added_sections / get_removed_sections возвращают дельту относительно исходного списка."""
        d = SectionDialog(['A', 'B'])
        qtbot.addWidget(d)
        d.name_edit.setText('C')
        d._add_section()
        d.list_widget.selectRow(0)  # удаляем 'A'
        d._remove_selected()
        assert d.get_added_sections() == ['C']
        assert d.get_removed_sections() == ['A']

    def test_insert_position_no_anchor(self, qtbot):
        """Без строки-якоря радиокнопок нет, положение — 'above' (в начало)."""
        d = SectionDialog([], anchor_row=None)
        qtbot.addWidget(d)
        assert d.radio_above is None and d.radio_below is None
        assert d.get_insert_position() == 'above'

    def test_insert_position_with_anchor(self, qtbot):
        """С якорем доступны радиокнопки; по умолчанию выбрано 'above'."""
        d = SectionDialog([], anchor_row=4, anchor_text='Кирпич')
        qtbot.addWidget(d)
        assert d.radio_above.isChecked()
        assert d.get_insert_position() == 'above'
        d.radio_below.setChecked(True)
        assert d.get_insert_position() == 'below'


class TestSettingsDialog:
    def test_defaults(self, qtbot):
        """Значения по умолчанию соответствуют константам приложения."""
        d = SettingsDialog()
        qtbot.addWidget(d)
        v = d.get_values()
        assert v['undo_limit'] == UNDO_LIMIT_DEFAULT
        assert v['autosave_mode'] == AUTOSAVE_MODE_EVENTS
        assert v['koeff_work'] == pytest.approx(1.0)
        assert all(v['autosave_events'][key] for key, _ in AUTOSAVE_EVENTS)

    def test_set_get_roundtrip(self, qtbot):
        """set_values → get_values сохраняет все настройки."""
        values = {
            'folder': '/tmp/db',
            'export': '/tmp/out',
            'koeff_work': 1.25,
            'koeff_material': 0.9,
            'undo_limit': 120,
            'autosave_mode': AUTOSAVE_MODE_INTERVAL,
            'autosave_interval_min': 15,
            'autosave_events': {key: (i % 2 == 0) for i, (key, _) in enumerate(AUTOSAVE_EVENTS)},
        }
        d = SettingsDialog()
        qtbot.addWidget(d)
        d.set_values(values)
        got = d.get_values()
        assert got['folder'] == '/tmp/db'
        assert got['export'] == '/tmp/out'
        assert got['koeff_work'] == pytest.approx(1.25)
        assert got['koeff_material'] == pytest.approx(0.9)
        assert got['undo_limit'] == 120
        assert got['autosave_mode'] == AUTOSAVE_MODE_INTERVAL
        assert got['autosave_interval_min'] == 15
        assert got['autosave_events'] == values['autosave_events']

    def test_unknown_mode_falls_back_to_events(self, qtbot):
        """Неизвестный режим автосохранения даёт откат на первый пункт (events)."""
        d = SettingsDialog()
        qtbot.addWidget(d)
        d.set_values({'autosave_mode': 'no-such-mode'})
        assert d.get_values()['autosave_mode'] == AUTOSAVE_MODE_EVENTS

    def test_autosave_controls_enabled_by_mode(self, qtbot):
        """В режиме интервала активен спиннер, в режиме событий — чекбоксы."""
        d = SettingsDialog()
        qtbot.addWidget(d)
        # Режим по умолчанию — events
        assert not d.autosave_interval_spin.isEnabled()
        assert all(cb.isEnabled() for cb in d.autosave_event_checks.values())
        # Переключаемся на interval
        idx = d.autosave_mode_combo.findData(AUTOSAVE_MODE_INTERVAL)
        d.autosave_mode_combo.setCurrentIndex(idx)
        assert d.autosave_interval_spin.isEnabled()
        assert all(not cb.isEnabled() for cb in d.autosave_event_checks.values())

    def test_folder_strip(self, qtbot):
        """Пробелы вокруг пути папки срезаются в get_values."""
        d = SettingsDialog()
        qtbot.addWidget(d)
        d.folder_edit.setText('  /path/with/spaces  ')
        assert d.get_values()['folder'] == '/path/with/spaces'


class TestNewDatabaseDialog:
    def test_defaults(self, qtbot):
        """По умолчанию имя базы — smeta_db, папка содержит рабочий каталог."""
        d = NewDatabaseDialog()
        qtbot.addWidget(d)
        folder, name = d.get_values()
        assert name == 'smeta_db'
        assert folder.endswith('db')

    def test_get_values_strip(self, qtbot):
        d = NewDatabaseDialog()
        qtbot.addWidget(d)
        d.folder_edit.setText(' C:\\data ')
        d.name_edit.setText(' my_db ')
        assert d.get_values() == ('C:\\data', 'my_db')

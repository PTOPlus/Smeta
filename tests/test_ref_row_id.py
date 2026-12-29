# -*- coding: utf-8 -*-
"""Регрессия п.4 аудита: id записи берётся из таблицы, а не из df.iloc[row]."""
from types import SimpleNamespace

import pytest
from PyQt6.QtWidgets import (
    QWidget, QTableWidget, QLineEdit, QLabel,
)

from db_manager import DatabaseManager
from ui.mixins.ref_crud_mixin import RefCrudMixin


@pytest.fixture
def db(tmp_path):
    manager = DatabaseManager(str(tmp_path), "ref_db")
    yield manager
    manager.close()


class _RefHost(RefCrudMixin, QWidget):
    """Минимальный носитель RefCrudMixin: таблицы и статус без главного окна."""

    def __init__(self, manager):
        super().__init__()
        self.db_mgr = manager
        self.koeff_work = 1.0
        self.koeff_material = 1.0
        self.messages = []
        self._status = SimpleNamespace(showMessage=self.messages.append)
        self.works_table = QTableWidget(self)
        self.works_table.setColumnCount(5)
        self.materials_table = QTableWidget(self)
        self.materials_table.setColumnCount(5)
        self.links_works_table = QTableWidget(self)
        self.links_works_table.setColumnCount(2)
        self.links_table = QTableWidget(self)
        self.links_table.setColumnCount(7)
        self.link_work_filter = QLineEdit(self)
        self.link_work_name_label = QLabel(self)
        self.link_work_unit_label = QLabel(self)
        self._link_works = []

    @property
    def _db(self):
        return self.db_mgr

    def _refresh_works_combo(self):
        pass  # комбобокс вкладки «Смета» в этом хосте не нужен


class TestRefRowId:
    def test_edit_writes_record_from_cell_id(self, db, qtbot):
        """Кэш изменился после заполнения таблицы — правка идёт в свою запись."""
        a = db.add_work("A", "м2", 1.0, 1.0)
        db.add_work("B", "м2", 2.0, 2.0)
        db.add_work("C", "м2", 3.0, 3.0)
        host = _RefHost(db)
        qtbot.addWidget(host)
        host._fill_ref_table(host.works_table, db.get_works())
        # Кэш стал [B, C, D], таблица по-прежнему [A, B, C].
        db.add_work("D", "м2", 4.0, 4.0)
        db.delete_work(a)
        item = host.works_table.item(1, 1)   # строка таблицы показывает B
        item.setText("B_new")
        host._on_work_item_changed(item)
        assert db.get_work_by_name("B_new") is not None
        assert db.get_work_by_name("C") is not None   # не переименована

    def test_stale_row_does_not_write(self, db, qtbot):
        """Запись удалена — правка не создаёт данных и обновляет таблицу."""
        db.add_work("A", "м2", 1.0, 1.0)
        c = db.add_work("C", "м2", 3.0, 3.0)
        host = _RefHost(db)
        qtbot.addWidget(host)
        host._fill_ref_table(host.works_table, db.get_works())
        db.delete_work(c)
        item = host.works_table.item(1, 1)
        item.setText("X")
        host._on_ref_item_changed(item, "work")
        assert db.get_work_by_name("X") is None
        assert host.works_table.rowCount() == 1


class TestLinkRowIds:
    def test_edit_after_material_rename(self, db, qtbot):
        """Материал переименован после заполнения — правка расхода не теряется."""
        wid = db.add_work("W", "м2", 10.0, 10.0)
        mid = db.add_material("M", "шт", 5.0, 5.0)
        db.add_work_material_link(wid, mid, 2.0, 2.0, round_up=True)
        host = _RefHost(db)
        qtbot.addWidget(host)
        host._refresh_link_works_combo()
        db.update_material(mid, name="M_new")   # имя в таблице связей устарело
        item = host.links_table.item(0, 2)
        item.setText("3")
        host._on_link_item_changed(item)
        mat = db.get_work_with_materials("W")["materials"][0]
        assert float(mat["consumption_1"]) == 3.0
        assert mat["round_up"] is True          # флаг не сброшен
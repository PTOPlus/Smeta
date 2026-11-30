# -*- coding: utf-8 -*-
"""Тесты менеджера базы данных (db_manager.py) на временной SQLite-базе."""
import os

import pytest

from db_manager import DatabaseManager


@pytest.fixture
def db(tmp_path):
    """Создаёт пустую БД во временной папке и закрывает её после теста."""
    manager = DatabaseManager(str(tmp_path), "test_db")
    yield manager
    manager.close()


class TestWorksAndMaterials:
    def test_add_and_find_work(self, db):
        wid = db.add_work("Кровля", "м2", 100.0, 90.0)
        work = db.get_work_by_name("Кровля")
        assert work is not None
        assert int(work["id"]) == wid
        assert float(work["price_1"]) == 100.0

    def test_add_and_find_material(self, db):
        mid = db.add_material("Техноэласт", "шт", 50.0, 45.0)
        mat = db.get_material_by_name("Техноэласт")
        assert mat is not None
        assert int(mat["id"]) == mid

    def test_delete_work_cascades_links(self, db):
        wid = db.add_work("Кровля", "м2", 100.0, 90.0)
        mid = db.add_material("Мат", "шт", 10.0, 9.0)
        db.add_work_material_link(wid, mid, 2.0, 2.0)
        assert db.has_work_material_link(wid, mid)
        db.delete_work(wid)
        assert not db.has_work_material_link(wid, mid)

    def test_persistence_after_flush_and_reopen(self, tmp_path):
        manager = DatabaseManager(str(tmp_path), "persist_db")
        manager.add_work("Работа", "м2", 1.0, 2.0)
        manager.flush()
        manager.close()

        reopened = DatabaseManager(str(tmp_path), "persist_db")
        try:
            work = reopened.get_work_by_name("Работа")
            assert work is not None
        finally:
            reopened.close()


class TestWorkWithMaterials:
    def test_get_work_with_materials(self, db):
        wid = db.add_work("Кровля", "м2", 100.0, 90.0)
        mid = db.add_material("Мат", "шт", 10.0, 9.0)
        db.add_work_material_link(wid, mid, 2.0, 1.5, round_up=True)

        data = db.get_work_with_materials("Кровля")
        assert data is not None
        assert len(data["materials"]) == 1
        mat = data["materials"][0]
        assert mat["name"] == "Мат"
        assert mat["consumption_1"] == 2.0
        assert mat["round_up"] is True

    def test_upsert_materials_bulk(self, db):
        db.add_material("Мат A", "шт", 10.0, 9.0)
        added, updated = db.upsert_materials_bulk([
            {"name": "Мат A", "unit": "шт", "price_1": 12.0, "price_2": 11.0},
            {"name": "Мат B", "unit": "кг", "price_1": 5.0, "price_2": 4.0},
        ])
        assert added == 1
        assert updated == 1
        assert float(db.get_material_by_name("Мат A")["price_1"]) == 12.0


class TestSplitPrices:
    def _rec(self, code, name="Товар", price=100.0):
        return {
            "code": code, "name": name, "unit": "шт",
            "price_no_vat": price, "price_vat": round(price * 1.22, 2),
            "kind": "материал", "group_code": "1", "group_name": "Группа",
        }

    def test_incremental_add_update_remove(self, db):
        # Первая загрузка — добавление
        stats = db.update_split_prices_incremental([
            self._rec("A", price=100), self._rec("B", price=200),
        ])
        assert stats == {"added": 2, "updated": 0, "removed": 0}
        assert db.count_split_prices() == 2

        # Вторая загрузка: A обновляем, B нет в файле, C новый
        stats = db.update_split_prices_incremental([
            self._rec("A", price=150), self._rec("C", price=300),
        ])
        assert stats == {"added": 1, "updated": 1, "removed": 1}
        assert db.count_split_prices() == 2

        # A обновлена
        df = db.search_split_prices(query="", kind="")
        row_a = df[df["code"] == "A"].iloc[0]
        assert float(row_a["price_no_vat"]) == 150.0

    def test_ids_are_sequential(self, db):
        db.update_split_prices_incremental([
            self._rec("A"), self._rec("B"), self._rec("C"),
        ])
        df = db.get_split_prices()
        assert list(df["id"]) == [1, 2, 3]

    def test_search_by_query_and_kind(self, db):
        db.update_split_prices_incremental([
            self._rec("91.01", name="Экскаватор", price=1000),
        ])
        # Меняем тип на машину для проверки фильтра по типу
        db.split_prices_cache.loc[
            db.split_prices_cache["code"] == "91.01", "kind"] = "машины и механизмы"
        db.split_prices_dirty = True

        found = db.search_split_prices(query="экскаватор", kind="машины и механизмы")
        assert len(found) == 1
        none_found = db.search_split_prices(query="экскаватор", kind="материал")
        assert len(none_found) == 0

    def test_search_sql_path_after_save(self, db):
        # После сохранения кэш не dirty → поиск идёт через SQL
        db.update_split_prices_incremental([self._rec("X", name="Цемент")])
        db.save_split_prices_now()
        found = db.search_split_prices(query="цемент")
        assert len(found) == 1
        assert found.iloc[0]["code"] == "X"


class TestBackupRotation:
    def test_backup_created_and_rotated(self, tmp_path):
        manager = DatabaseManager(str(tmp_path), "bak_db")
        manager.add_work("W", "м2", 1.0, 1.0)
        manager.flush()  # создаёт бэкап
        import glob
        backups = glob.glob(os.path.join(str(tmp_path), "bak_db.db.*.bak"))
        assert len(backups) >= 1
        manager.close()

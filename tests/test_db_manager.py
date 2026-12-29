# -*- coding: utf-8 -*-
"""Тесты менеджера базы данных (db_manager.py) на временной SQLite-базе."""
import os
import sqlite3
import threading
import time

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

    def test_add_after_delete_keeps_other_rows(self, db):
        """Добавление после удаления не должно перезаписывать чужую строку.

        После фильтрации по id метки индекса DataFrame имеют пропуски;
        наивный ``df.loc[len(df)]`` попадал в существующую метку.
        """
        a = db.add_work("A", "м2", 1.0, 1.0)
        b = db.add_work("B", "м2", 2.0, 2.0)
        db.add_work("C", "м2", 3.0, 3.0)
        db.delete_work(b)
        d = db.add_work("D", "м2", 4.0, 4.0)

        names = set(db.get_works()["name"].astype(str))
        assert names == {"A", "C", "D"}
        db.reload()
        assert set(db.get_works()["name"].astype(str)) == {"A", "C", "D"}
        assert d in set(db.get_works()["id"].astype(int))
        assert a in set(db.get_works()["id"].astype(int))


class TestExcelMigration:
    def test_migrates_legacy_xlsx(self, tmp_path):
        """Excel-миграция запускается, хотя connect() создаёт .db заранее."""
        import pandas as pd

        df = pd.DataFrame([{
            "Работа": "Кровля", "Ед_изм_раб": "м2",
            "Материал": "Мат", "Ед_изм": "шт",
            "Расход_1": 2, "Цена_мат_1": 10, "Цена_раб_1": 100,
            "Расход_2": 1, "Цена_мат_2": 9, "Цена_раб_2": 90,
        }])
        df.to_excel(os.path.join(str(tmp_path), "legacy.xlsx"), index=False)

        manager = DatabaseManager(str(tmp_path), "legacy")
        try:
            assert list(manager.get_works()["name"]) == ["Кровля"]
            assert list(manager.get_materials()["name"]) == ["Мат"]
            assert len(manager.work_materials_cache) == 1
            assert os.path.exists(os.path.join(str(tmp_path), "legacy_backup.xlsx"))
        finally:
            manager.close()

        reopened = DatabaseManager(str(tmp_path), "legacy")
        try:
            assert list(reopened.get_works()["name"]) == ["Кровля"]
        finally:
            reopened.close()


class TestConcurrency:
    """Два экземпляра DatabaseManager на одном файле БД (общий доступ)."""

    def _work_names(self, manager):
        manager.reload()
        return set(manager.get_works()["name"].astype(str))

    def test_two_instances_keep_both_inserts(self, tmp_path):
        m1 = DatabaseManager(str(tmp_path), "shared")
        m2 = DatabaseManager(str(tmp_path), "shared")
        try:
            m1.add_work("Работа A", "м2", 10.0, 9.0)
            m2.add_work("Работа B", "м2", 20.0, 19.0)

            # Обе вставки должны сохраниться: вторая запись не перезаписывает
            # таблицу целиком и не удаляет строку «которой нет в её кэше».
            assert {"Работа A", "Работа B"} <= self._work_names(m1)
            assert {"Работа A", "Работа B"} <= self._work_names(m2)

            # id не конфликтуют (генерируются SQLite через lastrowid)
            ids = m1.get_works()["id"].tolist()
            assert len(ids) == len(set(ids))
        finally:
            m1.close()
            m2.close()

    def test_edits_of_different_rows_do_not_conflict(self, tmp_path):
        m1 = DatabaseManager(str(tmp_path), "shared2")
        m2 = DatabaseManager(str(tmp_path), "shared2")
        try:
            wid_a = m1.add_work("A", "м2", 1.0, 1.0)
            m2.reload()
            wid_b = m2.add_work("B", "м2", 2.0, 2.0)
            m1.reload()

            # Каждый правит свою строку — обе правки должны дойти до БД.
            m1.update_work(wid_a, price_1=111.0)
            m2.update_work(wid_b, price_1=222.0)

            m1.reload()
            works = m1.get_works().set_index("name")
            assert float(works.loc["A", "price_1"]) == 111.0
            assert float(works.loc["B", "price_1"]) == 222.0
        finally:
            m1.close()
            m2.close()

    def test_split_prices_delta_does_not_wipe_other_instance(self, tmp_path):
        m1 = DatabaseManager(str(tmp_path), "split_shared")
        m2 = DatabaseManager(str(tmp_path), "split_shared")

        def rec(code):
            return {"code": code, "name": code, "unit": "шт",
                    "price_no_vat": 1.0, "price_vat": 1.22,
                    "kind": "материал", "group_code": "1", "group_name": "G"}
        try:
            # Оба открыты на пустой БД. Каждый загружает свой файл сплит-формы.
            m1.update_split_prices_incremental([rec("A")])
            m1.save_split_prices_now()
            m2.update_split_prices_incremental([rec("B")])
            m2.save_split_prices_now()

            # Прежняя реализация (DELETE FROM split_prices + INSERT) стёрла бы A.
            m1.reload()
            codes = set(m1.get_split_prices()["code"].astype(str))
            assert {"A", "B"} <= codes
        finally:
            m1.close()
            m2.close()

    def test_rev_and_external_change_detection(self, tmp_path):
        m1 = DatabaseManager(str(tmp_path), "rev_db")
        m2 = DatabaseManager(str(tmp_path), "rev_db")
        try:
            rev0 = m1.rev
            m1.add_work("X", "м2", 1.0, 1.0)
            assert m1.rev > rev0
            # Второй экземпляр видит рост ревизии и может перезагрузиться.
            assert m2.check_external_changes()
            m2.reload()
            assert not m2.check_external_changes()
            assert "X" in set(m2.get_works()["name"].astype(str))
        finally:
            m1.close()
            m2.close()

    def test_write_waits_for_busy_lock(self, tmp_path):
        manager = DatabaseManager(str(tmp_path), "busy_db")
        db_path = manager.sqlite_path
        # Внешнее соединение захватывает блокировку записи на 0.4 с.
        blocker = sqlite3.connect(db_path, timeout=5, check_same_thread=False)
        blocker.execute("BEGIN IMMEDIATE")
        released = threading.Event()

        def release():
            time.sleep(0.4)
            blocker.commit()
            blocker.close()
            released.set()

        t = threading.Thread(target=release)
        t.start()
        try:
            start = time.monotonic()
            # busy_timeout должен дождаться освобождения блокировки, а не упасть.
            manager.add_work("После блокировки", "м2", 5.0, 5.0)
            elapsed = time.monotonic() - start
            assert released.wait(2.0)
            assert elapsed >= 0.3  # действительно ждали блокировку
            manager.reload()
            assert "После блокировки" in set(manager.get_works()["name"].astype(str))
        finally:
            t.join(timeout=3)
            manager.close()

    def test_backup_rotation_ignores_foreign_backups(self, tmp_path):
        manager = DatabaseManager(str(tmp_path), "foreign_bak")
        try:
            # Чужой бэкап (другое имя пользователя) не должен удаляться.
            foreign = os.path.join(str(tmp_path), "foreign_bak.db.other_user.20200101_000000_000000.bak")
            with open(foreign, "w", encoding="utf-8") as f:
                f.write("x")
            manager.add_work("W", "м2", 1.0, 1.0)
            manager.flush()
            assert os.path.exists(foreign)
        finally:
            manager.close()


class TestCorruptedData:
    """Повреждённые данные не должны приводить к потере справочника или падению."""

    def test_invalid_id_does_not_wipe_works_table(self, tmp_path):
        # Регрессия: `DELETE FROM works WHERE id` (любое ненулевое id истинно)
        # стирал ВСЮ таблицу при одной повреждённой строке в кэше.
        manager = DatabaseManager(str(tmp_path), "bad_id")
        try:
            manager.add_work("Валидная A", "м2", 10.0, 9.0)
            manager.add_work("Валидная B", "м2", 20.0, 18.0)
            manager.flush()
            # Подменяем id одной строки кэша на нечисловой (имитация повреждения).
            manager.works_cache = manager.works_cache.copy()
            manager.works_cache["id"] = manager.works_cache["id"].astype(object)
            manager.works_cache.iloc[0, manager.works_cache.columns.get_loc("id")] = "abc"
            manager._normalize_id_cache("works")
            # В кэше осталась одна валидная строка.
            assert len(manager.works_cache) == 1
            manager.reload()
            names = set(manager.get_works()["name"].astype(str))
            # Валидные работы в БД уцелели.
            assert "Валидная B" in names
        finally:
            manager.close()

    def test_dangling_link_get_work_with_materials_no_crash(self, db):
        wid = db.add_work("Кровля", "м2", 100.0, 90.0)
        mid = db.add_material("Мат", "шт", 10.0, 9.0)
        db.add_work_material_link(wid, mid, 2.0, 1.5)
        # Добавляем в кэш связь на несуществующий материал.
        import pandas as pd
        dangling = pd.DataFrame([{
            "work_id": wid, "material_id": 99999,
            "consumption_1": 1.0, "consumption_2": 1.0, "round_up": 0,
        }])
        db.work_materials_cache = pd.concat(
            [db.work_materials_cache, dangling], ignore_index=True)

        data = db.get_work_with_materials("Кровля")
        assert data is not None
        # Валидная связь на месте, висячая пропущена без IndexError.
        assert [m["name"] for m in data["materials"]] == ["Мат"]

    def test_dangling_link_get_legacy_dataframe_no_crash(self, db):
        wid = db.add_work("Кровля", "м2", 100.0, 90.0)
        mid = db.add_material("Мат", "шт", 10.0, 9.0)
        db.add_work_material_link(wid, mid, 2.0, 1.5)
        import pandas as pd
        dangling = pd.DataFrame([{
            "work_id": wid, "material_id": 99999,
            "consumption_1": 1.0, "consumption_2": 1.0, "round_up": 0,
        }])
        db.work_materials_cache = pd.concat(
            [db.work_materials_cache, dangling], ignore_index=True)

        df = db.get_legacy_dataframe()
        assert list(df["Материал"]) == ["Мат"]

    def test_invalid_link_keys_are_dropped_not_all(self, db):
        # Повреждённая связь (нечисловой ключ) не должна удалять валидные.
        wid = db.add_work("Кровля", "м2", 100.0, 90.0)
        mid = db.add_material("Мат", "шт", 10.0, 9.0)
        db.add_work_material_link(wid, mid, 2.0, 1.5)
        db.flush()
        import pandas as pd
        db.work_materials_cache = pd.concat([
            db.work_materials_cache,
            pd.DataFrame([{"work_id": "abc", "material_id": mid,
                           "consumption_1": 1.0, "consumption_2": 1.0,
                           "round_up": 0}]),
        ], ignore_index=True)
        db._normalize_link_keys()
        assert len(db.work_materials_cache) == 1
        db.reload()
        assert len(db.work_materials_cache) == 1

    def test_null_round_up_treated_as_disabled(self, tmp_path):
        # NULL/NaN в round_up не должен превращаться в True через bool(NaN).
        manager = DatabaseManager(str(tmp_path), "null_round_up")
        try:
            wid = manager.add_work("Кровля", "м2", 100.0, 90.0)
            mid = manager.add_material("Мат", "шт", 10.0, 9.0)
            manager.add_work_material_link(wid, mid, 2.0, 1.5, round_up=False)
            manager.flush()
            # Имитируем NULL в колонке round_up напрямую в SQLite.
            manager.conn.execute(
                "UPDATE work_materials SET round_up=NULL "
                "WHERE work_id=? AND material_id=?", (wid, mid))
            manager.conn.commit()
            manager.reload()

            row = manager.work_materials_cache.iloc[0]
            assert int(row["round_up"]) == 0
            data = manager.get_work_with_materials("Кровля")
            assert data is not None
            assert data["materials"][0]["round_up"] is False
        finally:
            manager.close()


class TestSplitPricesSafety:
    def test_empty_incremental_does_not_clear_catalog(self, db):
        # Пустой файл/битый список не должен стирать справочник цен.
        rec = {
            "code": "A", "name": "Товар", "unit": "шт",
            "price_no_vat": 10.0, "price_vat": 12.2,
            "kind": "материал", "group_code": "1", "group_name": "Г",
        }
        db.update_split_prices_incremental([rec])
        assert db.count_split_prices() == 1
        stats = db.update_split_prices_incremental([])
        assert stats == {"added": 0, "updated": 0, "removed": 0}
        assert db.count_split_prices() == 1


class TestSearchRegexSafety:
    """Поиск не должен падать на regex-символах и трактовать их как шаблон."""

    def test_search_works_with_regex_chars(self, db):
        db.add_work("Кровля [рулонная]", "м2", 100.0, 90.0)
        db.add_work("Штукатурка", "м2", 50.0, 45.0)
        # Раньше «[» роняла .str.contains с ошибкой «unterminated character set».
        found = db.search_works("[рулонная]")
        assert list(found["name"]) == ["Кровля [рулонная]"]
        assert db.search_works("(нет такого").empty

    def test_search_materials_with_regex_chars(self, db):
        db.add_material("Труба (ПВХ)", "м", 10.0, 9.0)
        found = db.search_materials("(ПВХ)")
        assert list(found["name"]) == ["Труба (ПВХ)"]

    def test_split_prices_in_memory_regex_chars(self, db):
        rec = {
            "code": "A", "name": "Кабель [ВВГ]", "unit": "м",
            "price_no_vat": 10.0, "price_vat": 12.2,
            "kind": "материал", "group_code": "1", "group_name": "Электрика",
        }
        db.update_split_prices_incremental([rec])
        # Принудительно идём через путь в памяти (split_prices_dirty).
        db.split_prices_dirty = True
        found = db.search_split_prices(query="[ВВГ]", kind="")
        assert len(found) == 1

    def test_split_prices_sql_like_wildcards_escaped(self, db):
        db.update_split_prices_incremental([
            {"code": code, "name": name, "unit": "шт",
             "price_no_vat": 10.0, "price_vat": 12.2,
             "kind": "материал", "group_code": "1", "group_name": "Г"}
            for code, name in (("A", "Скидка 100%"), ("B", "Скидка 100 руб"))
        ])
        db.flush()
        # «%» в запросе — обычный символ, а не «любая подстрока».
        found = db.search_split_prices(query="100%", kind="")
        assert list(found["name"]) == ["Скидка 100%"]
        # «_» тоже не wildcard.
        assert db.search_split_prices(query="Скидка_", kind="").empty


class TestDuplicateNames:
    """Дубликаты имён не плодятся, поиск по имени регистронезависим."""

    def test_add_work_duplicate_returns_existing_id(self, db):
        wid = db.add_work("Кровля", "м2", 100.0, 90.0)
        same = db.add_work(" кровля ", "м2", 200.0, 180.0)
        assert same == wid
        assert len(db.get_works()) == 1

    def test_add_material_duplicate_returns_existing_id(self, db):
        mid = db.add_material("Техноэласт", "шт", 50.0, 45.0)
        same = db.add_material("ТЕХНОЭЛАСТ", "шт", 60.0, 55.0)
        assert same == mid
        assert len(db.get_materials()) == 1

    def test_get_by_name_case_insensitive(self, db):
        db.add_work("Кровля", "м2", 100.0, 90.0)
        db.add_material("Мат", "шт", 10.0, 9.0)
        assert db.get_work_by_name("КРОВЛЯ") is not None
        assert db.get_material_by_name("мат") is not None

    def test_upsert_materials_bulk_case_insensitive(self, db):
        added, updated = db.upsert_materials_bulk([
            {"name": "Цемент", "unit": "кг", "price_1": 10.0, "price_2": 9.0},
        ])
        assert (added, updated) == (1, 0)
        added, updated = db.upsert_materials_bulk([
            {"name": "цемент", "unit": "кг", "price_1": 12.0, "price_2": 11.0},
        ])
        assert (added, updated) == (0, 1)
        assert len(db.get_materials()) == 1

    def test_upsert_materials_bulk_renames_cache(self, db):
        """Переименование через upsert обновляет имя и в кэше, и в БД.

        Поиск идёт по нормализованному имени (_norm_name), поэтому
        «Цемент» и «цемент» — одна запись. Ранее кэш сохранял старое имя,
        а в БД уходило новое — кэш и БД расходились.
        """
        db.upsert_materials_bulk([
            {"name": "Цемент", "unit": "кг", "price_1": 10.0, "price_2": 9.0},
        ])
        added, updated = db.upsert_materials_bulk([
            {"name": "цемент", "unit": "кг", "price_1": 12.0, "price_2": 11.0},
        ])
        assert (added, updated) == (0, 1)
        # Кэш обновлён
        assert list(db.get_materials()["name"]) == ["цемент"]
        # После перезагрузки имя тоже новое
        db.flush()
        db.reload()
        assert list(db.get_materials()["name"]) == ["цемент"]
        assert db.get_material_by_name("Цемент") is not None


class TestLegacyMigration:
    def test_old_seven_column_format_migrates(self, tmp_path):
        import pandas as pd
        # Старый формат без колонок В2/расхода 2 — раньше миграция
        # отказывалась и создавала пустую БД.
        df = pd.DataFrame([
            {"Работа": "Кровля", "Ед_изм_раб": "м2",
             "Материал": "Мат", "Ед_изм": "шт",
             "Расход_1": 2.0, "Цена_мат_1": 5.0, "Цена_раб_1": 100.0},
        ])
        df.to_excel(tmp_path / "smeta_db.xlsx", index=False)

        manager = DatabaseManager(str(tmp_path), "smeta_db")
        try:
            work = manager.get_work_by_name("Кровля")
            assert work is not None
            assert float(work["price_1"]) == 100.0
            mat = manager.get_material_by_name("Мат")
            assert mat is not None
            data = manager.get_work_with_materials("Кровля")
            assert [m["name"] for m in data["materials"]] == ["Мат"]
        finally:
            manager.close()

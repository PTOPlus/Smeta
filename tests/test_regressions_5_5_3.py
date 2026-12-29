# -*- coding: utf-8 -*-
"""Регрессионные тесты на закрытые пункты аудита (версия 5.5.3).

Покрывают: черновик заблокированной сметы; порядок смены папки БД в настройках;
откат выбора базы в комбобоксе; жизненный цикл SplitFormLoadThread и остановку
при закрытии; один push undo на редактирование доп. расхода; режим «без базы»;
id вместо позиции строки; откат нечисловой цены в «Связях» и кросс-обновление
таблиц; round_up=None в менеджере; проверку работы в _add_link; сохранение
выбора работы по id; обновление меток цен; clamp_koeff(NaN/inf);
build_work_block(None, None); _cell(decimals).
"""
import json
import os
import time
from types import SimpleNamespace

import pytest
from PyQt6.QtWidgets import (
    QComboBox, QDialog, QDoubleSpinBox, QInputDialog, QLabel, QLineEdit,
    QMessageBox, QProgressBar, QPushButton, QTableView, QTableWidget,
    QTableWidgetItem, QWidget,
)

import smeta_core as core
from constants import AUTOSAVE_MODE_EVENTS, AUTOSAVE_MODE_INTERVAL, KOEFF_MAX
from db_manager import DatabaseManager
from smeta_core import to_float
from ui.base import BaseMixin
from ui.common import _cell
from ui.mixins.db_mixin import DbMixin
from ui.mixins.draft_mixin import DraftMixin
from ui.mixins.io_mixin import IoMixin
from ui.mixins.ref_crud_mixin import RefCrudMixin
from ui.mixins.settings_mixin import SettingsMixin
from ui.mixins.smeta_edit_mixin import SmetaEditMixin
from ui.smeta_tab import SmetaTabMixin
from ui.split_tab import SplitTabMixin
from widgets import SplitPriceTableModel


@pytest.fixture
def db(tmp_path):
    manager = DatabaseManager(str(tmp_path), "reg_db")
    yield manager
    manager.close()


def _status_stub(messages):
    return SimpleNamespace(showMessage=messages.append)


# ---------------------------------------------------------------------------
# Черновик заблокированной сметы
# ---------------------------------------------------------------------------
class _DraftHost(DraftMixin):
    """Носитель DraftMixin без GUI: только нужные атрибуты и заглушки."""

    def __init__(self, folder):
        self.db_folder = str(folder)
        self.smeta_rows = [(1, "Работа: X", "м2", "-", 1, 10, 10, "-", 1, 9, 9)]
        self.smeta_title = "Смета"
        self.sections = []
        self.extra_overhead1 = self.extra_overhead2 = 0.0
        self.extra_lifting1 = self.extra_lifting2 = 0.0
        self.extra_trash1 = self.extra_trash2 = 0.0
        self.extra_betonopump1 = self.extra_betonopump2 = 0.0
        self._smeta_local_edits = False
        self._smeta_locked = False
        self._draft_dirty = True
        self.autosave_mode = AUTOSAVE_MODE_EVENTS
        self.autosave_interval_min = 5
        self.autosave_events = {}
        self.messages = []
        self.timer_stops = 0
        self._status = _status_stub(self.messages)
        self._draft_timer = SimpleNamespace(stop=self._stop, start=lambda *a: None)

    def _stop(self):
        self.timer_stops += 1


class TestLockedDraft:
    def test_unlocked_writes_and_stops_timer(self, tmp_path):
        host = _DraftHost(tmp_path)
        assert host._save_draft_now() is True
        assert host.timer_stops == 1
        assert host._draft_dirty is False
        with open(host._draft_path(), encoding="utf-8") as f:
            assert json.load(f)["current_state"]["title"] == "Смета"

    def test_locked_skips_write(self, tmp_path):
        host = _DraftHost(tmp_path)
        host._smeta_locked = True
        assert host._save_draft_now() is False
        assert not os.path.exists(host._draft_path())
        assert host._draft_dirty is False
        assert host.timer_stops == 1          # дебаунс остановлен и при отказе
        assert any("другой базе" in m for m in host.messages)

    def test_locked_keeps_foreign_draft_intact(self, tmp_path):
        host = _DraftHost(tmp_path)
        path = host._draft_path()
        with open(path, "wb") as f:
            f.write(b'{"current_state": {"title": "foreign"}}')
        with open(path, "rb") as f:
            before = f.read()
        host._smeta_locked = True
        host._save_draft_now()
        with open(path, "rb") as f:
            assert f.read() == before

    def test_autosave_tick_no_false_success_when_locked(self, tmp_path):
        host = _DraftHost(tmp_path)
        host.autosave_mode = AUTOSAVE_MODE_INTERVAL
        host._smeta_locked = True
        host._autosave_tick()
        assert not any("автосохранён" in m for m in host.messages)

    def test_autosave_tick_no_false_success_on_write_error(self, tmp_path):
        host = _DraftHost(tmp_path / "missing")   # папки нет → запись упадёт
        host.autosave_mode = AUTOSAVE_MODE_INTERVAL
        host._autosave_tick()
        assert not any("автосохранён" in m for m in host.messages)
        assert any("Ошибка сохранения черновика" in m for m in host.messages)

    def test_autosave_tick_reports_success_when_written(self, tmp_path):
        host = _DraftHost(tmp_path)
        host.autosave_mode = AUTOSAVE_MODE_INTERVAL
        host._autosave_tick()
        assert any("автосохранён" in m for m in host.messages)


# ---------------------------------------------------------------------------
# Настройки: смена папки БД только через _switch_database
# ---------------------------------------------------------------------------
def _fake_settings_dialog(values):
    class _Dlg:
        def __init__(self, parent=None):
            pass

        def set_values(self, v):
            pass

        def exec(self):
            return QDialog.DialogCode.Accepted

        def get_values(self):
            return dict(values)
    return _Dlg


class _SettingsHost(SettingsMixin):
    def __init__(self, folder, switch_ok=True):
        self.db_folder = str(folder)
        self.db_name = "base"
        self.export_folder = str(folder)
        self.koeff_work = 1.0
        self.koeff_material = 1.0
        self.undo_limit = 50
        self.autosave_mode = AUTOSAVE_MODE_EVENTS
        self.autosave_interval_min = 5
        self.autosave_events = {}
        self._undo_stack = []
        self.messages = []
        self._status = _status_stub(self.messages)
        self.switch_ok = switch_ok
        self.switch_calls = []      # (db_folder на момент вызова, новая папка)
        self.saved_folders = []

    def _apply_autosave_settings(self):
        pass

    def _update_koeff_label(self):
        pass

    def _save_settings(self):
        self.saved_folders.append(self.db_folder)

    def _switch_database(self, folder, name):
        self.switch_calls.append((self.db_folder, folder))
        if self.switch_ok:
            self.db_folder = folder
            self._save_settings()
            return True
        return False


class TestSettingsFolderSwitch:
    def _values(self, new_folder):
        return {'folder': str(new_folder), 'export': '', 'koeff_work': 1.0,
                'koeff_material': 1.0, 'undo_limit': 50,
                'autosave_mode': AUTOSAVE_MODE_EVENTS,
                'autosave_interval_min': 5, 'autosave_events': {}}

    def test_folder_not_assigned_before_switch(self, tmp_path, monkeypatch):
        old = tmp_path / "old"
        old.mkdir()
        new = tmp_path / "new"
        host = _SettingsHost(old)
        monkeypatch.setattr("ui.mixins.settings_mixin.SettingsDialog",
                            _fake_settings_dialog(self._values(new)))
        host.show_settings()
        # Ключевая регрессия: _switch_database сохраняет черновик текущей базы,
        # и на момент вызова db_folder обязан указывать на СТАРУЮ папку.
        assert host.switch_calls == [(str(old), str(new))]
        assert host.db_folder == str(new)
        assert host.saved_folders[-1] == str(new)

    def test_failed_switch_restores_folder_in_settings(self, tmp_path, monkeypatch):
        old = tmp_path / "old"
        old.mkdir()
        host = _SettingsHost(old, switch_ok=False)
        monkeypatch.setattr("ui.mixins.settings_mixin.SettingsDialog",
                            _fake_settings_dialog(self._values(tmp_path / "new")))
        host.show_settings()
        assert host.db_folder == str(old)
        assert host.saved_folders[-1] == str(old)


# ---------------------------------------------------------------------------
# Комбобокс базы: откат при отмене/ошибке
# ---------------------------------------------------------------------------
class _DbHost(DbMixin):
    def __init__(self, result):
        self.db_folder = "db"
        self.db_name = "base_a"
        self.db_mgr = object()
        self.result = result
        self.calls = []
        self.db_combo = QComboBox()
        self.db_combo.addItems(["base_a", "base_b"])
        self.db_combo.setCurrentText("base_a")
        self.db_combo.currentTextChanged.connect(self._on_db_selected)

    def _switch_database(self, folder, name):
        self.calls.append(name)
        return self.result


class TestDbComboRevert:
    def test_revert_on_failed_switch(self, qtbot):
        host = _DbHost(False)
        qtbot.addWidget(host.db_combo)
        host.db_combo.setCurrentText("base_b")
        assert host.calls == ["base_b"]
        assert host.db_combo.currentText() == "base_a"

    def test_keeps_selection_on_success(self, qtbot):
        host = _DbHost(True)
        qtbot.addWidget(host.db_combo)
        host.db_combo.setCurrentText("base_b")
        assert host.db_combo.currentText() == "base_b"

    def test_restore_adds_missing_name(self, qtbot):
        host = _DbHost(False)
        qtbot.addWidget(host.db_combo)
        host.db_name = "base_c"          # нет в списке (файл в другой папке)
        host._restore_db_combo_selection()
        assert host.db_combo.currentText() == "base_c"


# ---------------------------------------------------------------------------
# Сплит-форма: поток, остановка, режим без БД
# ---------------------------------------------------------------------------
class _SplitHost(SplitTabMixin, QWidget):
    def __init__(self, db_mgr=None):
        super().__init__()
        self.db_mgr = db_mgr
        self.split_load_thread = None
        self._split_shutting_down = False
        self.export_folder = ""
        self.messages = []
        self._status = _status_stub(self.messages)
        self.split_progress = QProgressBar(self)
        self.split_cancel_btn = QPushButton(self)
        self.split_filter_edit = QLineEdit(self)
        self.split_kind_combo = QComboBox(self)
        self.split_kind_combo.addItems(["Все"])
        self.split_count_label = QLabel(self)
        self._split_model = SplitPriceTableModel()
        self.split_table = QTableView(self)
        self.split_table.setModel(self._split_model)

    @property
    def _db(self):
        raise AssertionError("Обращение к БД в этом тесте запрещено")


def _patch_open_file(monkeypatch, path):
    monkeypatch.setattr("ui.split_tab.QFileDialog.getOpenFileName",
                        staticmethod(lambda *a, **k: (str(path), "")))


def _slow_read(path, progress=None):
    for i in range(300):
        if progress is not None and not progress(i, 300):
            return [], {"cancelled": True}
        time.sleep(0.01)
    return [], {"cancelled": False}


class TestSplitThreadLifecycle:
    def test_parent_and_delete_later(self, qtbot, tmp_path, monkeypatch):
        host = _SplitHost(db_mgr=object())
        qtbot.addWidget(host)
        _patch_open_file(monkeypatch, tmp_path / "missing.xlsx")
        monkeypatch.setattr(QMessageBox, "critical", staticmethod(lambda *a, **k: None))
        host._load_split_form()
        thread = host.split_load_thread
        assert thread is not None
        assert thread.parent() is host        # владеет C++ → обнуление ссылки безопасно
        deleted = []
        thread.destroyed.connect(lambda *_: deleted.append(True))
        qtbot.waitUntil(lambda: host.split_load_thread is None, timeout=10000)
        qtbot.waitUntil(lambda: bool(deleted), timeout=10000)

    def test_shutdown_without_thread(self, qtbot):
        host = _SplitHost()
        qtbot.addWidget(host)
        assert host._shutdown_split_load() is True

    def test_shutdown_cancels_running_thread(self, qtbot, tmp_path, monkeypatch):
        host = _SplitHost(db_mgr=object())
        qtbot.addWidget(host)
        monkeypatch.setattr("widgets.read_split_form", _slow_read)
        _patch_open_file(monkeypatch, tmp_path / "any.xlsx")
        host._load_split_form()
        thread = host.split_load_thread
        qtbot.waitUntil(thread.isRunning, timeout=5000)
        assert host._shutdown_split_load(timeout_ms=5000) is True
        assert not thread.isRunning()
        assert host.split_load_thread is None
        assert host._split_shutting_down is True

    def test_late_signals_ignored_during_shutdown(self, qtbot, monkeypatch):
        host = _SplitHost(db_mgr=object())
        qtbot.addWidget(host)
        host._split_shutting_down = True
        shown = []
        monkeypatch.setattr(QMessageBox, "information",
                            staticmethod(lambda *a, **k: shown.append(a)))
        monkeypatch.setattr(QMessageBox, "critical",
                            staticmethod(lambda *a, **k: shown.append(a)))
        stats = {"cancelled": False, "imported": 0, "transport": 0,
                 "labor": 0, "no_price": 0}
        host._on_split_load_ready([], stats)   # не должно тронуть БД (_db бросает)
        host._on_split_load_error("boom")
        host._on_split_load_progress(1, 10)
        assert shown == []
        assert host.messages == []


class TestSplitNoDatabase:
    def test_actions_warn_instead_of_crash(self, qtbot, monkeypatch):
        host = _SplitHost(db_mgr=None)
        qtbot.addWidget(host)
        warnings = []
        monkeypatch.setattr(QMessageBox, "warning",
                            staticmethod(lambda *a, **k: warnings.append(a)))
        host._refresh_split_view()
        host._load_split_form()
        host._export_split_prices()
        host._clear_split_prices()
        assert host.split_count_label.text() == "Записей: 0"
        assert host.split_load_thread is None
        assert len(warnings) == 3


# ---------------------------------------------------------------------------
# Доп. расходы: один push undo на редактирование
# ---------------------------------------------------------------------------
class _ExtraHost(SmetaEditMixin, BaseMixin, QWidget):
    def __init__(self):
        super().__init__()
        self.extra_table = QTableWidget(self)
        self.extra_table.setColumnCount(3)
        self.extra_table.setRowCount(1)
        for c in range(3):
            self.extra_table.setItem(0, c, QTableWidgetItem("0.00"))
        self._extra_hheader = self.extra_table.horizontalHeader()


class TestExtraSpinboxUndo:
    def test_single_cell_changed_and_no_push_when_unchanged(self, qtbot):
        host = _ExtraHost()
        qtbot.addWidget(host)
        events = []
        host.extra_table.cellChanged.connect(lambda r, c: events.append((r, c)))

        host._on_extra_cell_double_click(0, 1)
        spin = host.findChildren(QDoubleSpinBox)[-1]
        spin.setValue(12.5)
        spin.editingFinished.emit()
        spin.editingFinished.emit()            # Enter + потеря фокуса
        assert events == [(0, 1)]              # ровно один push
        assert host.extra_table.item(0, 1).text() == "12.50"

        host._on_extra_cell_double_click(0, 1)
        spin2 = host.findChildren(QDoubleSpinBox)[-1]
        spin2.editingFinished.emit()           # значение не менялось
        assert events == [(0, 1)]


# ---------------------------------------------------------------------------
# Справочник: id вместо позиции, откат цен, кросс-обновление, round_up
# ---------------------------------------------------------------------------
class _RefHost(RefCrudMixin, QWidget):
    def __init__(self, manager):
        super().__init__()
        self.db_mgr = manager
        self.koeff_work = 1.0
        self.koeff_material = 1.0
        self.messages = []
        self._status = _status_stub(self.messages)
        self.works_table = QTableWidget(self)
        self.works_table.setColumnCount(5)
        self.materials_table = QTableWidget(self)
        self.materials_table.setColumnCount(5)
        self.links_works_table = QTableWidget(self)
        self.links_works_table.setColumnCount(2)
        self.links_table = QTableWidget(self)
        self.links_table.setColumnCount(7)
        # Поля форм редактирования справочника: нужны методам, которые
        # работают через _ref_form_fields (_add_ref / _update_ref / _delete_ref).
        # В реальном окне их создаёт _create_ref_table_tab.
        self.ref_work_name = QLineEdit(self)
        self.ref_work_unit = QLineEdit(self)
        self.ref_work_price1 = QDoubleSpinBox(self)
        self.ref_work_price2 = QDoubleSpinBox(self)
        self.ref_mat_name = QLineEdit(self)
        self.ref_mat_unit = QLineEdit(self)
        self.ref_mat_price1 = QDoubleSpinBox(self)
        self.ref_mat_price2 = QDoubleSpinBox(self)
        self.works_filter_edit = QLineEdit(self)
        self.materials_filter_edit = QLineEdit(self)
        self.link_work_filter = QLineEdit(self)
        self.link_work_name_label = QLabel(self)
        self.link_work_unit_label = QLabel(self)
        self._link_works = []
        self.combo_refreshed = 0

    @property
    def _db(self):
        return self.db_mgr

    def _refresh_works_combo(self):
        self.combo_refreshed += 1


@pytest.fixture
def host(db, qtbot):
    h = _RefHost(db)
    qtbot.addWidget(h)
    return h


def _mat_row(table, name):
    for r in range(table.rowCount()):
        if table.item(r, 1).text() == name:
            return r
    raise AssertionError(f"Материал {name} не найден в таблице")


class TestRowIdInsteadOfPosition:
    def test_edit_uses_cell_id_after_cache_change(self, db, host):
        a = db.add_work("A", "м2", 1.0, 1.0)
        db.add_work("B", "м2", 2.0, 2.0)
        db.add_work("C", "м2", 3.0, 3.0)
        host._fill_ref_table(host.works_table, db.get_works())
        db.add_work("D", "м2", 4.0, 4.0)
        db.delete_work(a)                      # кэш стал [B, C, D]
        item = host.works_table.item(1, 1)     # строка показывает B
        item.setText("B_new")
        host._on_work_item_changed(item)
        assert db.get_work_by_name("B_new") is not None
        assert db.get_work_by_name("C") is not None

    def test_stale_row_refreshes_table(self, db, host):
        db.add_work("A", "м2", 1.0, 1.0)
        c = db.add_work("C", "м2", 3.0, 3.0)
        host._fill_ref_table(host.works_table, db.get_works())
        db.delete_work(c)
        item = host.works_table.item(1, 1)
        item.setText("X")
        host._on_ref_item_changed(item, "work")
        assert db.get_work_by_name("X") is None
        assert host.works_table.rowCount() == 1

    def test_link_edit_after_material_rename_keeps_round_up(self, db, host):
        wid = db.add_work("W", "м2", 10.0, 10.0)
        mid = db.add_material("M", "шт", 5.0, 5.0)
        db.add_work_material_link(wid, mid, 2.0, 2.0, round_up=True)
        host._refresh_link_works_combo()
        db.update_material(mid, name="M_new")  # имя в таблице связей устарело
        item = host.links_table.item(0, 2)
        item.setText("3")
        host._on_link_item_changed(item)
        mat = db.get_work_with_materials("W")["materials"][0]
        assert float(mat["consumption_1"]) == 3.0
        assert mat["round_up"] is True


class TestLinksPriceRollback:
    def test_invalid_price_restored_and_p1_not_zeroed(self, db, host):
        wid = db.add_work("W", "м2", 10.0, 10.0)
        mid = db.add_material("M", "шт", 100.0, 80.0)
        db.add_work_material_link(wid, mid, 2.0, 2.0)
        host._refresh_link_works_combo()

        bad = host.links_table.item(0, 4)      # Цена В1
        bad.setText("abc")
        host._on_link_item_changed(bad)
        assert to_float(host.links_table.item(0, 4).text()) == 100.0
        assert float(db.get_material_by_name("M")["price_1"]) == 100.0

        p2 = host.links_table.item(0, 5)
        p2.setText("90")
        host._on_link_item_changed(p2)
        mat = db.get_material_by_name("M")
        assert float(mat["price_1"]) == 100.0  # не обнулена через to_float("abc")
        assert float(mat["price_2"]) == 90.0


class TestCrossRefresh:
    def test_material_rename_updates_links(self, db, host):
        wid = db.add_work("W", "м2", 10.0, 10.0)
        mid = db.add_material("M", "шт", 5.0, 5.0)
        db.add_work_material_link(wid, mid, 2.0, 2.0)
        host._refresh_link_works_combo()
        host._fill_ref_table(host.materials_table, db.get_materials())
        item = host.materials_table.item(_mat_row(host.materials_table, "M"), 1)
        item.setText("M_new")
        host._on_material_item_changed(item)
        assert host.links_table.item(0, 0).text() == "M_new"

    def test_link_price_updates_materials_and_keeps_filter(self, db, host):
        wid = db.add_work("W", "м2", 10.0, 10.0)
        mid = db.add_material("M", "шт", 100.0, 80.0)
        db.add_material("Z", "шт", 1.0, 1.0)
        db.add_work_material_link(wid, mid, 2.0, 2.0)
        host._refresh_link_works_combo()
        host._fill_ref_table(host.materials_table, db.get_materials())
        host.materials_filter_edit.setText("M")
        host._filter_materials()

        p2 = host.links_table.item(0, 5)
        p2.setText("90")
        host._on_link_item_changed(p2)

        r_m = _mat_row(host.materials_table, "M")
        r_z = _mat_row(host.materials_table, "Z")
        assert to_float(host.materials_table.item(r_m, 4).text()) == 90.0
        assert host.materials_table.isRowHidden(r_m) is False
        assert host.materials_table.isRowHidden(r_z) is True

    def test_material_delete_refreshes_links(self, db, host, monkeypatch):
        wid = db.add_work("W", "м2", 10.0, 10.0)
        mid = db.add_material("M", "шт", 5.0, 5.0)
        db.add_work_material_link(wid, mid, 2.0, 2.0)
        host._refresh_link_works_combo()
        host._fill_ref_table(host.materials_table, db.get_materials())
        row = _mat_row(host.materials_table, "M")
        host.materials_table.setCurrentCell(row, 1)
        host.materials_table.selectRow(row)
        monkeypatch.setattr(QMessageBox, "question",
                            staticmethod(lambda *a, **k: QMessageBox.StandardButton.Yes))
        host._delete_ref("material")
        assert host.links_table.rowCount() == 0


class TestRoundUpDefault:
    def test_none_preserves_existing_flag(self, db):
        wid = db.add_work("W", "м2", 1.0, 1.0)
        mid = db.add_material("M", "шт", 1.0, 1.0)
        db.add_work_material_link(wid, mid, 2.0, 2.0, round_up=True)
        db.add_work_material_link(wid, mid, 3.0, 3.0)      # без флага
        mat = db.get_work_with_materials("W")["materials"][0]
        assert float(mat["consumption_1"]) == 3.0
        assert mat["round_up"] is True

    def test_none_means_false_for_new_link(self, db):
        wid = db.add_work("W", "м2", 1.0, 1.0)
        mid = db.add_material("M", "шт", 1.0, 1.0)
        db.add_work_material_link(wid, mid, 1.0, 1.0)
        assert db.get_work_with_materials("W")["materials"][0]["round_up"] is False

    def test_explicit_false_overrides(self, db):
        wid = db.add_work("W", "м2", 1.0, 1.0)
        mid = db.add_material("M", "шт", 1.0, 1.0)
        db.add_work_material_link(wid, mid, 2.0, 2.0, round_up=True)
        db.add_work_material_link(wid, mid, 2.0, 2.0, round_up=False)
        assert db.get_work_with_materials("W")["materials"][0]["round_up"] is False


class TestAddLink:
    def test_deleted_work_warns_instead_of_fk_crash(self, db, host, monkeypatch):
        wid = db.add_work("W", "м2", 1.0, 1.0)
        db.add_material("M", "шт", 1.0, 1.0)
        host._refresh_link_works_combo()
        db.delete_work(wid)                    # левая панель устарела
        warnings = []
        monkeypatch.setattr(QMessageBox, "warning",
                            staticmethod(lambda *a, **k: warnings.append(a)))
        monkeypatch.setattr(QInputDialog, "getItem",
                            staticmethod(lambda *a, **k: ("M", True)))
        monkeypatch.setattr(QInputDialog, "getDouble",
                            staticmethod(lambda *a, **k: (1.0, True)))
        host._add_link()                       # без проверки → IntegrityError
        assert warnings
        assert db.get_works().empty

    def test_existing_link_keeps_round_up(self, db, host, monkeypatch):
        wid = db.add_work("W", "м2", 1.0, 1.0)
        mid = db.add_material("M", "шт", 1.0, 1.0)
        db.add_work_material_link(wid, mid, 2.0, 2.0, round_up=True)
        host._refresh_link_works_combo()
        monkeypatch.setattr(QInputDialog, "getItem",
                            staticmethod(lambda *a, **k: ("M", True)))
        monkeypatch.setattr(QInputDialog, "getDouble",
                            staticmethod(lambda *a, **k: (5.0, True)))
        host._add_link()
        mat = db.get_work_with_materials("W")["materials"][0]
        assert float(mat["consumption_1"]) == 5.0
        assert mat["round_up"] is True


class TestLinksSelectionById:
    def test_selection_survives_rename(self, db, host):
        db.add_work("A", "м2", 1.0, 1.0)
        b = db.add_work("B", "м2", 2.0, 2.0)
        host._refresh_link_works_combo()
        host.links_works_table.setCurrentCell(1, 0)
        host.links_works_table.selectRow(1)
        db.update_work(b, name="B_new")
        host._refresh_link_works_combo()
        assert host._current_link_work() == "B_new"
        assert host._current_link_work_id() == b


class TestRefNoDatabase:
    def test_refresh_and_actions_do_not_raise(self, qtbot, monkeypatch):
        h = _RefHost(None)
        qtbot.addWidget(h)
        warnings = []
        monkeypatch.setattr(QMessageBox, "warning",
                            staticmethod(lambda *a, **k: warnings.append(a)))
        h._refresh_works_table()
        h._refresh_materials_table()
        h._refresh_link_works_combo()
        h._refresh_links_table()
        h._on_works_double_click(0, 1)
        h._on_materials_double_click(0, 1)
        h._add_ref("work")
        h._update_ref("material")
        h._delete_ref("work")
        h._add_link()
        h._remove_link()
        assert h.works_table.rowCount() == 0
        assert len(warnings) == 5


# ---------------------------------------------------------------------------
# Метки цен после программного выбора работы
# ---------------------------------------------------------------------------
class _SmetaHost(SmetaTabMixin, QWidget):
    def __init__(self, manager):
        super().__init__()
        self.db_mgr = manager
        self.work_combo = QComboBox(self)
        self.work_combo.setEditable(True)
        self.price1_label = QLabel("—", self)
        self.price2_label = QLabel("—", self)
        self.works_combo_list = []

    @property
    def _db(self):
        return self.db_mgr


class TestWorksComboLabels:
    def test_labels_updated_after_programmatic_selection(self, db, qtbot):
        db.add_work("A", "м2", 10.0, 9.0)
        db.add_work("B", "м2", 20.0, 18.0)
        host = _SmetaHost(db)
        qtbot.addWidget(host)
        host._refresh_works_combo()
        assert host.work_combo.currentText() == "A"
        assert host.price1_label.text() == "10.00"
        assert host.price2_label.text() == "9.00"
        assert host.works_combo_list == ["A", "B"]

    def test_labels_reset_without_database(self, db, qtbot):
        host = _SmetaHost(db)
        qtbot.addWidget(host)
        host.db_mgr = None
        host._refresh_works_combo()
        assert host.work_combo.count() == 0
        assert host.price1_label.text() == "—"
        assert host.works_combo_list == []


# ---------------------------------------------------------------------------
# Импорт без базы
# ---------------------------------------------------------------------------
class _IoHost(IoMixin):
    def __init__(self):
        self.db_mgr = None
        self.export_folder = ""
        self.messages = []
        self._status = _status_stub(self.messages)


class TestImportNoDatabase:
    def test_import_warns_instead_of_crash(self, monkeypatch, tmp_path):
        host = _IoHost()
        warnings = []
        monkeypatch.setattr("ui.mixins.io_mixin.QFileDialog.getOpenFileName",
                            staticmethod(lambda *a, **k: (str(tmp_path / "x.xlsx"), "")))
        monkeypatch.setattr(QMessageBox, "warning",
                            staticmethod(lambda *a, **k: warnings.append(a)))
        host._import_from_excel()
        assert len(warnings) == 1


# ---------------------------------------------------------------------------
# Ядро и хелперы
# ---------------------------------------------------------------------------
class TestClampKoeffNonFinite:
    def test_nan_returns_default(self):
        assert core.clamp_koeff(float("nan")) == 1.0
        assert core.clamp_koeff("nan") == 1.0
        assert core.clamp_koeff(float("nan"), default=2.0) == 2.0

    def test_inf_returns_default(self):
        assert core.clamp_koeff(float("inf")) == 1.0
        assert core.clamp_koeff(float("-inf")) == 1.0

    def test_range_still_clamped(self):
        assert core.clamp_koeff(99.0) == KOEFF_MAX
        assert core.clamp_koeff(0.0) == 0.1


class TestBuildWorkBlockNoSource:
    def test_returns_none_without_db_and_manager(self):
        assert core.build_work_block("X", 1.0, None, 1, None) is None


class TestCellDecimals:
    def test_default_behaviour_unchanged(self):
        assert _cell(1.0).text() == "1.0"
        assert _cell(None).text() == ""
        assert _cell("Сумма:").text() == "Сумма:"

    def test_explicit_decimals(self):
        assert _cell(1.0, True, 2).text() == "1.00"
        assert _cell(1.234, True, 3).text() == "1.234"
        assert _cell("Сумма:", False, 2).text() == "Сумма:"
        assert _cell(None, True, 2).text() == ""
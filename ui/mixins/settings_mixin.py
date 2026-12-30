# -*- coding: utf-8 -*-
"""Настройки приложения, ширины колонок, геометрия окна, миграция локальных файлов."""
import os
import json

from PyQt6.QtWidgets import QTableWidget, QDialog, QMessageBox
from PyQt6.QtCore import QByteArray, QTimer

from constants import (
    COLUMN_WIDTHS_FILE, SETTINGS_FILE, DRAFT_FILE,
    UNDO_LIMIT_DEFAULT, UNDO_LIMIT_MIN, UNDO_LIMIT_MAX,
    AUTOSAVE_MODE_EVENTS, AUTOSAVE_MODE_INTERVAL,
    AUTOSAVE_INTERVAL_DEFAULT_MIN, AUTOSAVE_INTERVAL_MIN, AUTOSAVE_INTERVAL_MAX,
    AUTOSAVE_EVENTS,
)
from smeta_core import clamp_koeff
from dialogs import SettingsDialog
from app_logging import get_logger
from ui.common import _user_suffix, _get_base_dir, _is_dir_writable

logger = get_logger("app")


class SettingsMixin:
    """Сохранение/загрузка настроек, ширин колонок и геометрии окна."""

    # Дебаунс записи ширин колонок (мс): сигнал sectionResized приходит
    # на каждое движение разделителя.
    _COLUMN_WIDTHS_DEBOUNCE_MS = 800

    # ------------------------------------------------------------------
    # Пользовательские пути локальных файлов + однократная миграция
    # ------------------------------------------------------------------

    def _column_widths_path(self):
        """Путь к файлу ширин колонок таблиц (попользовательский)."""
        return os.path.join(self.db_folder, f"column_widths_{_user_suffix()}.json")

    def _window_geometry_path(self):
        """Путь к файлу геометрии окна (попользовательский)."""
        return os.path.join(self.db_folder, f"window_geometry_{_user_suffix()}.hex")

    def _migrate_local_files(self):
        """Переносит общие локальные файлы в попользовательские (однократно).

        Если в папке БД есть файл ``smeta_draft.json`` (без суффикса), а
        пользовательский не существует — переименовывает. То же для
        ``column_widths.json`` и ``window_geometry.hex``.
        """
        def _migrate(old_name, new_path):
            """Переименовывает общий файл в попользовательский, если он есть."""
            old_path = os.path.join(self.db_folder, old_name)
            if os.path.exists(old_path) and not os.path.exists(new_path):
                try:
                    os.rename(old_path, new_path)
                    logger.info("Миграция локального файла: %s → %s", old_name, new_path)
                except OSError:
                    logger.exception("Не удалось перенести локальный файл: %s", old_name)

        _migrate(DRAFT_FILE, self._draft_path())
        _migrate(COLUMN_WIDTHS_FILE, self._column_widths_path())
        _migrate("window_geometry.hex", self._window_geometry_path())

    # =======================================================================
    # Сохранение / Загрузка ширин колонок и геометрии окна
    # =======================================================================
    def _save_column_widths(self):
        """Сохраняет ширины колонок всех таблиц в JSON-файл.

        Собирает текущие ширины колонок таблиц (smeta_table, works_table,
        materials_table, links_works_table, links_table, extra_table,
        split_table) и размер разделения панелей вкладки «Связи»
        (links_splitter) и записывает их в файл column_widths.json в папке
        базы данных. Вызывается при изменении ширины любой колонки (сигнал
        sectionResized), перемещении разделителя панелей и при закрытии окна.

        Запись откладывается на дебаунс (_COLUMN_WIDTHS_DEBOUNCE_MS): сигнал
        sectionResized приходит на каждое движение разделителя, а перетаскивание
        заголовок-заголовка вызывает его десятки раз — без дебаунса файл
        переписывался бы на каждый пиксель.
        """
        timer = getattr(self, "_column_widths_timer", None)
        if timer is None:
            timer = QTimer(self)
            timer.setSingleShot(True)
            timer.timeout.connect(self._save_column_widths_now)
            self._column_widths_timer = timer
        timer.start(self._COLUMN_WIDTHS_DEBOUNCE_MS)

    def _save_column_widths_now(self):
        """Немедленно записывает ширины колонок в файл (без дебаунса)."""
        try:
            widths = {
                "smeta_table": self._get_widths(self.smeta_table),
                "works_table": self._get_widths(self.works_table),
                "materials_table": self._get_widths(self.materials_table),
                "links_works_table": self._get_widths(self.links_works_table),
                "links_table": self._get_widths(self.links_table),
                "extra_table": self._get_widths(self.extra_table),
                "split_table": self._get_widths(self.split_table),
                "links_splitter": list(self.links_splitter.sizes()),
            }
            path = self._column_widths_path()
            with open(path, "w", encoding="utf-8") as f:
                json.dump(widths, f, ensure_ascii=False)
        except Exception:
            logger.exception("Не удалось сохранить ширины колонок")

    @staticmethod
    def _column_count(table):
        """Возвращает количество колонок таблицы для любого её типа.

        У QTableWidget есть собственный метод columnCount(), у QTableView его
        нет — число колонок берётся из модели.

        Args:
            table (QTableWidget | QTableView): таблица.

        Returns:
            int: количество колонок (0, если модель ещё не установлена).
        """
        if isinstance(table, QTableWidget):
            return table.columnCount()
        model = table.model()
        return model.columnCount() if model is not None else 0

    @classmethod
    def _get_widths(cls, table):
        """Возвращает список текущих ширин колонок таблицы.

        Args:
            table (QTableWidget | QTableView): таблица.

        Returns:
            list[int]: ширины колонок в пикселях.
        """
        return [table.columnWidth(c) for c in range(cls._column_count(table))]

    def _load_column_widths(self):
        """Загружает ширины колонок всех таблиц из JSON-файла.

        Читает файл column_widths.json из папки базы данных и применяет
        сохранённые ширины ко всем таблицам, а также размер разделения
        панелей вкладки «Связи». Если файл отсутствует или повреждён,
        метод завершается без ошибок. Вызывается при инициализации
        главного окна.
        """
        try:
            path = self._column_widths_path()
            if not os.path.exists(path):
                return
            with open(path, "r", encoding="utf-8") as f:
                widths = json.load(f)

            self._apply_widths(self.smeta_table, widths.get("smeta_table"))
            self._apply_widths(self.works_table, widths.get("works_table"))
            self._apply_widths(self.materials_table, widths.get("materials_table"))
            self._apply_widths(self.links_works_table, widths.get("links_works_table"))
            self._apply_widths(self.links_table, widths.get("links_table"))
            self._apply_widths(self.extra_table, widths.get("extra_table"))
            self._apply_widths(self.split_table, widths.get("split_table"))
            self._apply_splitter_sizes(self.links_splitter, widths.get("links_splitter"))
        except Exception:
            logger.exception("Не удалось загрузить ширины колонок")

    @staticmethod
    def _apply_splitter_sizes(splitter, sizes):
        """Применяет сохранённые размеры панелей QSplitter.

        Args:
            splitter (QSplitter): разделитель панелей.
            sizes (list[int] | None): размеры панелей в пикселях. Если
                значение None, не является списком нужной длины или
                содержит некорректные числа — размеры не меняются.
        """
        if not isinstance(sizes, (list, tuple)):
            return
        if len(sizes) != splitter.count():
            return
        try:
            values = [int(s) for s in sizes]
        except (TypeError, ValueError):
            return
        if any(v <= 0 for v in values):
            return
        splitter.setSizes(values)

    @classmethod
    def _apply_widths(cls, table, widths):
        """Применяет список ширин к таблице, если количество колонок совпадает.

        Args:
            table (QTableWidget | QTableView): таблица, к которой применяются ширины.
            widths (list[int] | None): список ширин колонок в пикселях.
                Если None или длина не совпадает с количеством колонок таблицы,
                метод завершается без изменений.
        """
        if widths is None or len(widths) != cls._column_count(table):
            return
        for col, w in enumerate(widths):
            try:
                table.setColumnWidth(col, int(w))
            except (ValueError, OverflowError):
                pass

    def _save_window_geometry(self):
        """Сохраняет размер и позицию главного окна в HEX-файл.

        Использует QMainWindow.saveGeometry() для сериализации состояния окна
        (размер, позиция, состояние развёрнутости) и записывает его в hex-строку
        в файл window_geometry.hex в папке базы данных. Вызывается при закрытии
        окна (closeEvent).
        """
        try:
            geo = self.saveGeometry()
            path = self._window_geometry_path()
            with open(path, "w", encoding="utf-8") as f:
                f.write(geo.data().hex())
        except Exception:
            logger.exception("Не удалось сохранить геометрию окна")

    def _load_window_geometry(self):
        """Загружает размер и позицию главного окна из HEX-файла.

        Читает hex-строку из файла window_geometry.hex и восстанавливает
        состояние окна через QMainWindow.restoreGeometry(). Если файл
        отсутствует или повреждён, окно открывается с размером по умолчанию.
        Вызывается при инициализации главного окна.
        """
        try:
            path = self._window_geometry_path()
            if not os.path.exists(path):
                return False
            with open(path, "r", encoding="utf-8") as f:
                hex_str = f.read().strip()

            if not hex_str:
                return False

            if not self.restoreGeometry(QByteArray.fromHex(hex_str.encode("ascii"))):
                logger.warning("Геометрия окна не восстановлена (файл повреждён или от другой версии Qt)")
                return False
            return True
        except Exception:
            logger.exception("Не удалось загрузить геометрию окна")
            return False

    # =======================================================================
    # Сохранение / Загрузка настроек
    # =======================================================================
    def _load_settings(self):
        """Загружает настройки приложения из JSON-файла в рабочей папке.

        Читает файл settings.json и восстанавливает пути к папкам базы данных
        и экспорта, а также коэффициент цены В1 от В2.
        Вызывается при инициализации главного окна до создания БД.
        Пути проверяются на доступность: если папка недоступна для записи,
        используется значение по умолчанию.
        Устанавливает self._settings_db_valid = True, если файл настроек
        существует и путь к базе данных доступен.
        """
        try:
            path = os.path.join(_get_base_dir(), SETTINGS_FILE)
            if not os.path.exists(path):
                return
            with open(path, "r", encoding="utf-8") as f:
                settings = json.load(f)
            if "db_folder" in settings:
                candidate = settings["db_folder"]
                if _is_dir_writable(candidate):
                    self.db_folder = candidate
                    self._settings_db_valid = True
                else:
                    logger.warning("Папка БД из настроек недоступна: %s. Используется: %s",
                                   candidate, self.db_folder)
            if "export_folder" in settings:
                candidate = settings["export_folder"]
                if _is_dir_writable(candidate):
                    self.export_folder = candidate
                else:
                    logger.warning("Папка экспорта из настроек недоступна: %s. Используется: %s",
                                   candidate, self.export_folder)
            # Коэффициенты В1 от В2 ограничиваются диапазоном KOEFF_MIN..KOEFF_MAX
            # (те же границы, что в диалоге настроек): в settings.json можно
            # записать любое число, а нулевой/отрицательный коэффициент ломает
            # автоподстановку. Логика clamp — в smeta_core.clamp_koeff.
            if "koeff_work" in settings:
                self.koeff_work = clamp_koeff(settings["koeff_work"])
            elif "koeff_price" in settings:
                # Обратная совместимость со старой настройкой koeff_price
                self.koeff_work = clamp_koeff(settings["koeff_price"])
                self.koeff_material = clamp_koeff(settings["koeff_price"])
            if "koeff_material" in settings:
                self.koeff_material = clamp_koeff(settings["koeff_material"])

            # История действий (Undo/Redo): лимит запоминаемых действий.
            try:
                undo_limit = int(settings.get("undo_limit", UNDO_LIMIT_DEFAULT))
            except (TypeError, ValueError):
                undo_limit = UNDO_LIMIT_DEFAULT
            self.undo_limit = max(UNDO_LIMIT_MIN, min(UNDO_LIMIT_MAX, undo_limit))

            # Автосохранение черновика: режим, интервал и перечень условий.
            mode = settings.get("autosave_mode", AUTOSAVE_MODE_EVENTS)
            self.autosave_mode = (mode if mode in (AUTOSAVE_MODE_EVENTS, AUTOSAVE_MODE_INTERVAL)
                                  else AUTOSAVE_MODE_EVENTS)
            try:
                interval = int(settings.get("autosave_interval_min",
                                            AUTOSAVE_INTERVAL_DEFAULT_MIN))
            except (TypeError, ValueError):
                interval = AUTOSAVE_INTERVAL_DEFAULT_MIN
            self.autosave_interval_min = max(AUTOSAVE_INTERVAL_MIN,
                                             min(AUTOSAVE_INTERVAL_MAX, interval))
            saved_events = settings.get("autosave_events")
            if isinstance(saved_events, dict):
                for key, _ in AUTOSAVE_EVENTS:
                    if key in saved_events:
                        self.autosave_events[key] = bool(saved_events[key])
        except Exception:
            logger.exception("Не удалось загрузить настройки")

    def _save_settings(self):
        """Сохраняет настройки приложения в JSON-файл в рабочей папке.

        Записывает текущие значения db_folder, export_folder, koeff_work и
        koeff_material в файл settings.json. Вызывается после сохранения
        настроек в диалоге и при закрытии окна.
        """
        try:
            settings = {
                "db_folder": self.db_folder,
                "export_folder": self.export_folder,
                "koeff_work": self.koeff_work,
                "koeff_material": self.koeff_material,
                "undo_limit": self.undo_limit,
                "autosave_mode": self.autosave_mode,
                "autosave_interval_min": self.autosave_interval_min,
                "autosave_events": dict(self.autosave_events),
            }
            path = os.path.join(_get_base_dir(), SETTINGS_FILE)
            with open(path, "w", encoding="utf-8") as f:
                json.dump(settings, f, ensure_ascii=False, indent=2)
        except Exception:
            logger.exception("Не удалось сохранить настройки в %s", SETTINGS_FILE)
            try:
                self._status.showMessage(
                    "Не удалось сохранить настройки — подробности в smeta.log")
            except Exception:
                pass

    def show_settings(self):
        """Открывает диалог «Настройки» и применяет изменённые значения."""
        dlg = SettingsDialog(self)
        dlg.set_values({
            'folder': self.db_folder,
            'export': self.export_folder,
            'koeff_work': self.koeff_work,
            'koeff_material': self.koeff_material,
            'undo_limit': self.undo_limit,
            'autosave_mode': self.autosave_mode,
            'autosave_interval_min': self.autosave_interval_min,
            'autosave_events': self.autosave_events,
        })
        if dlg.exec() == QDialog.DialogCode.Accepted:
            values = dlg.get_values()
            new_folder = values['folder']
            # Папку не присваиваем заранее: _switch_database сначала сохраняет
            # черновик текущей базы, и _draft_path() должен указывать на СТАРУЮ
            # папку, иначе смета старой базы попадёт в черновик новой.
            folder_changed = bool(new_folder) and (
                os.path.normcase(os.path.abspath(new_folder))
                != os.path.normcase(os.path.abspath(self.db_folder)))
            if values['export']:
                self.export_folder = values['export']
            self.koeff_work = values['koeff_work']
            self.koeff_material = values['koeff_material']
            self.undo_limit = values['undo_limit']
            self.autosave_mode = values['autosave_mode']
            self.autosave_interval_min = values['autosave_interval_min']
            self.autosave_events = values['autosave_events']
            if len(self._undo_stack) > self.undo_limit:
                self._undo_stack = self._undo_stack[-self.undo_limit:]
            self._apply_autosave_settings()
            self._update_koeff_label()
            if folder_changed:
                try:
                    os.makedirs(new_folder, exist_ok=True)
                except OSError as e:
                    QMessageBox.critical(self, "Ошибка",
                                         f"Не удалось создать папку базы:\n{e}")
                    self._save_settings()
                    self._status.showMessage("Папка базы не изменена")
                    return
                # Остальные настройки уже присвоены — _switch_database сам
                # запишет их в settings.json вместе с новым путём.
                if not self._switch_database(new_folder, self.db_name):
                    self._save_settings()   # db_folder прежний → возвращаем его в файл
                    self._status.showMessage(
                        "Папка базы не изменена — остальные настройки применены")
                    return
                self._status.showMessage("Настройки сохранены, база переоткрыта")
            else:
                self._save_settings()
                self._status.showMessage("Настройки сохранены")

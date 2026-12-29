# -*- coding: utf-8 -*-
"""Работа с базами данных: переключение, опрос внешних изменений, блокировка сметы."""
import os

from PyQt6.QtWidgets import QMessageBox, QFileDialog, QDialog

from db_manager import DatabaseManager
from dialogs import NewDatabaseDialog, DatabaseStartupDialog
from app_logging import get_logger

logger = get_logger("app")


class DbMixin:
    """Управление базами данных и синхронизация справочника между копиями."""

    # =======================================================================
    # Общий доступ к БД (несколько копий программы на одном файле)
    # =======================================================================
    def _update_shared_indicator(self):
        """Обновляет индикатор ревизии БД в строке состояния."""
        if self.db_mgr is None:
            self.shared_db_label.setText("БД: нет соединения")
            return
        self.shared_db_label.setText(f"БД: rev {self._db.rev}")

    def _poll_external_changes(self):
        """Периодически проверяет, не изменил ли БД другой экземпляр программы.

        Если ревизия выросла и локальных незаписанных изменений нет —
        перезагружает кэши и обновляет таблицы справочника. При наличии
        локальных изменений показывает предупреждение (обновление вручную
        по Ctrl+R, чтобы не потерять правки).
        """
        if self.db_mgr is None:
            return
        try:
            # Не вмешиваемся в фоновую загрузку сплит-формы.
            thread = getattr(self, "split_load_thread", None)
            if thread is not None and thread.isRunning():
                return
            if not self._db.check_external_changes():
                self._update_shared_indicator()
                return
            if self._db.has_local_changes():
                self.shared_db_label.setText("⚠ БД изменена извне (Ctrl+R)")
                return
            self._reload_from_db(notify=True)
        except Exception:
            logger.exception("Ошибка проверки внешних изменений БД")

    def _reload_from_db(self, notify: bool = False):
        """Перезагружает кэши из БД и обновляет таблицы справочника.

        Args:
            notify (bool): показать сообщение в строке состояния.
        """
        if self.db_mgr is None:
            return
        self._db.reload()
        self._refresh_reference_views()
        self._update_shared_indicator()
        if notify:
            self._status.showMessage(
                "Справочник обновлён: получены изменения из другой копии программы")

    def _refresh_reference_views(self):
        """Обновляет таблицы справочника и выпадающие списки из кэшей БД."""
        self._refresh_works_table()
        self._refresh_materials_table()
        self._refresh_link_works_combo()
        self._refresh_links_table()
        self._refresh_works_combo()
        self._refresh_split_view()

    def _manual_refresh_from_db(self):
        """Принудительно обновляет справочник из БД (Ctrl+R / меню «Файл»).

        Перед перезагрузкой сохраняет локальные изменения (flush), чтобы
        ручное обновление не приводило к потере правок.
        """
        if self.db_mgr is None:
            self._status.showMessage("Нет соединения с базой данных")
            return
        try:
            self._db.flush()
            self._reload_from_db(notify=False)
            self._status.showMessage("Справочник обновлён из базы")
        except Exception as e:
            logger.exception("Ошибка ручного обновления справочника")
            self._status.showMessage(f"Ошибка обновления: {e}")

    # =======================================================================
    # Выбор базы данных
    # =======================================================================
    def _refresh_db_list(self):
        """Заполняет выпадающий список базами данных (.db) из папки базы."""
        self.db_combo.blockSignals(True)
        try:
            names = sorted(
                os.path.splitext(f)[0]
                for f in os.listdir(self.db_folder)
                if f.lower().endswith(".db")
            )
            # Активная база всегда присутствует в списке, даже если лежит в другой папке
            if self.db_name not in names:
                names.insert(0, self.db_name)
            self.db_combo.clear()
            self.db_combo.addItems(names)
            self.db_combo.setCurrentText(self.db_name)
        except Exception:
            logger.exception("Не удалось обновить список баз данных")
        finally:
            self.db_combo.blockSignals(False)

    def _on_db_selected(self, name):
        """Переключается на базу, выбранную в выпадающем списке.

        При отмене или ошибке возвращает в списке прежнюю базу: иначе список
        показывал бы имя базы, которая фактически не открыта, а повторный
        выбор того же пункта не породил бы сигнал currentTextChanged.
        """
        name = (name or "").strip()
        if not name or name == self.db_name:
            return
        if not self._switch_database(self.db_folder, name):
            self._restore_db_combo_selection()

    def _restore_db_combo_selection(self):
        """Возвращает в db_combo имя активной базы без порождения сигналов.

        db_combo нередактируемый: setCurrentText() для отсутствующего в списке
        имени не сработает, поэтому при необходимости пункт добавляется.
        """
        self.db_combo.blockSignals(True)
        try:
            idx = self.db_combo.findText(self.db_name)
            if idx < 0:
                self.db_combo.addItem(self.db_name)
                idx = self.db_combo.findText(self.db_name)
            self.db_combo.setCurrentIndex(idx)
        finally:
            self.db_combo.blockSignals(False)

    def _open_existing_db(self):
        """Открывает существующую базу данных через диалог выбора файла."""
        path, _ = QFileDialog.getOpenFileName(
            self, "Выберите файл базы данных", self.db_folder, "База данных (*.db);;Все файлы (*)"
        )
        if not path:
            return
        folder, filename = os.path.split(path)
        name = os.path.splitext(filename)[0]
        if not name:
            return
        if not self._switch_database(folder, name):
            self._restore_db_combo_selection()

    def _switch_database(self, folder, name):
        """Переключает приложение на указанную базу данных.

        Закрывает текущую базу (с сохранением), создаёт новый
        DatabaseManager и обновляет все таблицы и списки.

        Args:
            folder (str): папка с файлом базы данных.
            name (str): имя базы (без расширения).

        Returns:
            bool: True — переключение выполнено; False — пользователь отменил
                смену базы или базу открыть не удалось (текущая база остаётся).
        """
        try:
            if self._autosave_event_enabled("import_switch"):
                self._save_draft_now()
        except Exception:
            logger.exception("Ошибка сохранения черновика при переключении базы")

        # Несохранённые изменения сметы: предлагаем выгрузить файл до смены
        # базы (иначе после переключения смета будет заблокирована).
        if not self._confirm_save_before_switch():
            return False

        # Новый менеджер создаём ДО закрытия старого: если конструктор упадёт,
        # self.db_mgr остаётся рабочим соединением с прежней базой (раньше
        # старый менеджер уже был закрыт, и приложение ломалось при следующем
        # обращении к БД).
        try:
            new_mgr = DatabaseManager(folder, name)
        except Exception as e:
            QMessageBox.critical(self, "Ошибка", f"Не удалось открыть базу данных:\n{e}")
            return False

        if self.db_mgr is not None:
            try:
                self._db.flush()
            except Exception:
                logger.exception("Ошибка сохранения текущей БД при переключении")
            try:
                self._db.close()
            except Exception:
                logger.exception("Ошибка закрытия текущей БД при переключении")

        self.db_mgr = new_mgr
        self.db_folder = folder
        self.db_name = name  # присваиваем только после успешного открытия
        # Переносим локальные файлы новой папки БД в попользовательские и
        # обновляем снимок черновика для новой базы.
        self._migrate_local_files()
        self._refresh_startup_draft_snapshot()
        self._save_settings()
        self._refresh_db_list()
        # Сбрасываем поля поиска, чтобы новая база не отображалась
        # с фильтром, оставшимся от предыдущей.
        self.works_filter_edit.clear()
        self.materials_filter_edit.clear()
        self.split_filter_edit.clear()
        self._refresh_works_table()
        self._refresh_materials_table()
        self._refresh_link_works_combo()
        self._refresh_links_table()
        self._refresh_works_combo()
        self._refresh_split_view()
        # Смета относится к прежнему справочнику: блокируем редактирование,
        # чтобы нормы одной базы не смешивались с ценами другой.
        self._update_smeta_lock()
        self._status.showMessage(f"Активная база: {os.path.join(folder, name + '.db')}")
        if getattr(new_mgr, "is_network_db", False):
            QMessageBox.warning(
                self, "База данных на сетевом диске",
                "Выбранная база данных расположена на сетевом ресурсе.\n"
                "Режим WAL отключён; при одновременной работе возможны задержки."
            )
        return True

    def _show_startup_db_dialog(self):
        """Показывает диалог выбора базы данных при запуске, если настройки недоступны.

        Returns:
            bool: True, если пользователь выбрал базу; False при отмене.
        """
        dlg = DatabaseStartupDialog()
        if dlg.exec() != QDialog.DialogCode.Accepted:
            return False

        action, folder, name = dlg.get_result()
        if not folder or not name:
            return False

        self.db_folder = folder
        self.db_name = name
        self._save_settings()
        return True

    def _show_new_database_dialog(self):
        """Показывает диалог создания новой базы данных."""
        dlg = NewDatabaseDialog(self)
        if dlg.exec() == QDialog.DialogCode.Accepted:
            new_folder, new_name = dlg.get_values()
            if not new_folder or not new_name:
                QMessageBox.warning(self, "Ошибка", "Укажите папку и имя базы данных.")
                return

            # Подтверждение
            reply = QMessageBox.question(
                self, "Подтверждение",
                f'Создать новую базу "{new_name}" в папке:\n{new_folder}\n\n'
                f"Текущая база будет закрыта. Черновик будет сохранён.",
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
                QMessageBox.StandardButton.No,
            )
            if reply != QMessageBox.StandardButton.Yes:
                return

            # Создаём новую базу
            try:
                os.makedirs(new_folder, exist_ok=True)
                # _switch_database возвращает False при отмене или ошибке —
                # в этом случае сообщение «База создана» показывать нельзя.
                if not self._switch_database(new_folder, new_name):
                    return

                self._status.showMessage(f"База создана: {os.path.join(new_folder, new_name + '.db')}")
                QMessageBox.information(self, "База создана",
                                       f"Новая база данных создана:\n{os.path.join(new_folder, new_name + '.db')}")
            except Exception as e:
                QMessageBox.critical(self, "Ошибка создания базы", str(e))

    # =======================================================================
    # Блокировка сметы при смене базы
    # =======================================================================
    def _db_key(self):
        """Возвращает нормализованный путь к файлу активной базы данных."""
        return os.path.normcase(
            os.path.abspath(os.path.join(self.db_folder, self.db_name + ".db")))

    def _confirm_save_before_switch(self):
        """Спрашивает о сохранении несохранённых изменений сметы перед сменой базы.

        Returns:
            bool: True — переключение можно продолжать, False — пользователь
                отменил смену базы или сохранить файл не удалось.
        """
        if not self._smeta_unsaved or not self.smeta_rows:
            return True

        msg = QMessageBox(self)
        msg.setWindowTitle("Смена базы данных")
        msg.setIcon(QMessageBox.Icon.Question)
        msg.setText(
            "В смете есть несохранённые изменения.\n\n"
            "Сохранить смету в файл перед сменой базы?"
        )
        btn_save = msg.addButton("Сохранить в файл", QMessageBox.ButtonRole.AcceptRole)
        btn_skip = msg.addButton("Продолжить без сохранения", QMessageBox.ButtonRole.ActionRole)
        btn_cancel = msg.addButton("Отмена", QMessageBox.ButtonRole.RejectRole)
        msg.setDefaultButton(btn_save)
        msg.exec()

        clicked = msg.clickedButton()
        if clicked is None or clicked == btn_cancel:
            return False
        if clicked == btn_save:
            if not self._do_export_to_excel():
                return False
            self._smeta_unsaved = False
        return True

    def _update_smeta_lock(self):
        """Блокирует или разблокирует редактирование сметы при смене базы.

        Старая смета остаётся открытой на экране, но её значения норм и цен
        относятся к прежнему справочнику, поэтому кнопки добавления работ из
        новой базы и пересчёта блокируются, а вкладка показывает плашку
        «База изменена, редактирование недоступно». Разблокировка выполняется
        при создании новой сметы, её очистке или импорте из Excel.
        """
        locked = (bool(self.smeta_rows) and self._smeta_db_key is not None
                  and self._smeta_db_key != self._db_key())
        self._smeta_locked = locked
        if not locked:
            # Пустая смета или смета текущей базы — привязываем к активной базе.
            self._smeta_db_key = self._db_key()
        for widget in (self.work_combo, self.vol_spin,
                       self.btn_add_work, self.btn_recalc):
            widget.setEnabled(not locked)
        self.smeta_lock_banner.setVisible(locked)
        if locked:
            self._status.showMessage("База изменена, редактирование недоступно")

    def _rebind_smeta_to_db(self):
        """Привязывает текущую смету к активной базе и снимает блокировку."""
        self._smeta_db_key = self._db_key()
        self._update_smeta_lock()

    def _check_smeta_editable(self):
        """Проверяет, разрешено ли редактирование сметы.

        Returns:
            bool: True — редактирование разрешено; False — смета относится к
                другой базе (пользователю показано предупреждение).
        """
        if not self._smeta_locked:
            return True
        QMessageBox.warning(
            self, "Редактирование недоступно",
            "База изменена, редактирование сметы недоступно.\n\n"
            "Создайте новую смету, очистите её или импортируйте из Excel, "
            "чтобы продолжить работу с текущим справочником."
        )
        return False

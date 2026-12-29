# -*- coding: utf-8 -*-
"""
ui/mixins/smeta_edit_mixin.py — действия и редактирование сметы.

Добавление работы, разделы, пересчёт, отрисовка таблицы и итогов,
редактирование ячеек, контекстное меню, копирование/вставка, удаление
строк, новая смета и таблица дополнительных расходов.
"""
from PyQt6.QtWidgets import (
    QMessageBox, QInputDialog, QMenu, QDoubleSpinBox, QDialog, QLineEdit,
)
from PyQt6.QtCore import Qt
from PyQt6.QtGui import QAction, QColor, QFont

from smeta_core import (
    build_work_block, rebuild_smeta, resync_smeta_with_db, compute_grand_totals,
    to_float, is_section, is_work, is_total, is_material, clean_name,
    SECTION_PREFIX, CALC_HEADERS,
)
from constants import (
    FONT_FAMILY, FONT_SIZE,
    COL_NUM, COL_NORM1, COL_VOL1, COL_PRICE1,
    COL_COST1, COL_NORM2, COL_VOL2, COL_PRICE2, COL_COST2,
    EDITABLE_WORK, EDITABLE_MAT,
)
from dialogs import SectionDialog
from ui.common import _cell, _item, _series_value, _parse_number_or_none
from app_logging import get_logger

logger = get_logger("app")


class SmetaEditMixin:
    """Действия со сметой: добавление, разделы, пересчёт, правка ячеек."""

    # =======================================================================
    # Действия со сметой
    # =======================================================================
    def _add_work_row(self):
        """Добавляет в смету блок выбранной работы вместе с её материалами.

        Номер блока берётся из текущей длины сметы. Если работы нет в
        справочнике, показывается предупреждение с подсказкой, и смета
        не изменяется. Перед изменением состояние помещается в undo-стек.
        """
        work_name = self.work_combo.currentText().strip()
        if not work_name:
            QMessageBox.warning(self, "Ошибка", "Выберите или введите название работы.")
            return
        if self.db_mgr is None:
            # Без открытой базы build_work_block упал бы с TypeError на None.
            QMessageBox.warning(self, "Ошибка", "База данных не открыта.")
            return
        if not self._check_smeta_editable():
            return
        vol = self.vol_spin.value()
        block = build_work_block(work_name, vol, None, len(self.smeta_rows) + 1, self.db_mgr)
        if block is None:
            QMessageBox.warning(self, "Ошибка",
                                f'Работа "{work_name}" не найдена в справочнике.\n'
                                f'Сначала добавьте её во вкладку "Справочник → Работы".')
            return
        self._push_undo_state()
        self.smeta_rows.extend(block)
        self._save_draft("row_add_delete")
        self._update_table_from_rows()
        self._status.showMessage(f"Добавлена: {work_name} (объём: {vol})")

    def _show_section_dialog(self):
        """Открывает диалог управления разделами и применяет изменения.

        Новые разделы вставляются выше или ниже выбранной строки сметы
        (в диалоге выбирается положение). Если строка не выбрана, раздел
        добавляется в начало сметы. Удалённые разделы убираются из строк
        сметы, остальные строки сохраняют свои позиции. Предыдущее состояние
        кладётся в undo-стек, изменения сохраняются в черновик.
        """
        sel = self._smeta_table_selection.selectedRows()
        anchor_row = sel[0].row() if sel else self.smeta_table.currentRow()
        anchor_row = anchor_row if 0 <= anchor_row < len(self.smeta_rows) else None

        if not self._check_smeta_editable():
            return

        anchor_obj = None
        anchor_text = ""
        if anchor_row is not None:
            anchor_obj = self.smeta_rows[anchor_row]
            anchor_text = str(anchor_obj[1]).strip() if len(anchor_obj) > 1 else ""

        dlg = SectionDialog(self.sections, self, anchor_row=anchor_row, anchor_text=anchor_text)
        if dlg.exec() != QDialog.DialogCode.Accepted:
            return

        added = dlg.get_added_sections()
        removed = dlg.get_removed_sections()
        new_sections = dlg.get_sections()
        position = dlg.get_insert_position()
        if not added and not removed and new_sections == self.sections:
            return

        if added and anchor_row is not None:
            can_insert = (self._can_insert_section_below(anchor_row) if position == "below"
                          else self._can_insert_section_above(anchor_row))
            if not can_insert:
                QMessageBox.warning(
                    self, "Разделы",
                    "Нельзя вставить раздел в середину блока работы.\n"
                    "Выберите строку работы, итога по узлу или раздела."
                )
                return

        self._push_undo_state()

        if removed:
            removed_set = set(removed)
            self.smeta_rows = [
                r for r in self.smeta_rows
                if not (is_section(str(r[1]).strip()) and clean_name(str(r[1]).strip()) in removed_set)
            ]

        if added:
            section_rows = [
                ("", f"{SECTION_PREFIX}{name}", "", "", "", "", "", "", "", "", "")
                for name in added
            ]
            if anchor_row is None:
                insert_at = 0
            else:
                # Якорь ищем по объекту строки: удаление разделов могло
                # сдвинуть номера строк, но сами кортежи сохранены.
                insert_at = next((i for i, r in enumerate(self.smeta_rows) if r is anchor_obj), 0)
                if position == "below":
                    insert_at += 1
            self.smeta_rows[insert_at:insert_at] = section_rows

        self.sections = new_sections
        self.smeta_rows = rebuild_smeta(self.smeta_rows)
        self._update_table_from_rows()
        self._save_draft("section_create")

        if added:
            if anchor_row is None:
                where = "в начало сметы"
            else:
                where = "выше" if position == "above" else "ниже"
                where += " выбранной строки"
            self._status.showMessage(f"Раздел(ы) добавлены {where}")
        elif removed:
            self._status.showMessage("Раздел(ы) удалены")

    def _recalc_smeta(self):
        """Полностью пересчитывает смету по актуальным данным справочника.

        В отличие от простого пересчёта производных величин, смета заново
        собирается по справочнику: берутся текущие цены и единицы измерения
        работ, состав материалов, нормы расхода и флаги округления. Поэтому
        изменения связей (добавление/удаление материала у работы, правка
        нормы) применяются к уже составленной смете. Работы, отсутствующие в
        справочнике, остаются без изменений.

        Если в ячейках сметы (нормы расхода или цены) ранее были локальные
        правки пользователя, перед пересчётом показывается диалог выбора
        источника данных:
        - «Из справочника» — значения норм и цен заменяются актуальными
          данными справочника (локальные правки теряются);
        - «Локальные правки» — сохраняются введённые пользователем нормы и
          цены, пересчитываются только производные величины (объёмы, суммы,
          итоги);
        - «Отмена» — пересчёт не выполняется.

        Перед пересчётом текущее состояние сохраняется в undo-стек, поэтому
        пересчёт можно отменить (Ctrl+Z).
        """
        if self.db_mgr is None:
            # resync_smeta_with_db работает с db_manager: без базы пересчёт
            # по справочнику невозможен.
            QMessageBox.warning(self, "Ошибка", "База данных не открыта.")
            return
        use_reference = True
        if not self._check_smeta_editable():
            return
        if self._smeta_local_edits:
            choice = self._ask_recalc_source()
            if choice == "cancel":
                return
            use_reference = (choice == "reference")

        self._push_undo_state()
        try:
            self._db.flush()
        except Exception as e:
            self._status.showMessage(f"Не удалось сохранить базу: {e}")

        if use_reference:
            self.smeta_rows = resync_smeta_with_db(self.smeta_rows, None, self.db_mgr)
            self._smeta_local_edits = False
            message = "Смета пересчитана по справочнику"
        else:
            # Оставляем локальные нормы и цены пользователя, пересчитываем
            # только производные величины.
            self.smeta_rows = rebuild_smeta(self.smeta_rows)
            message = "Смета пересчитана с учётом локальных правок"

        self._update_table_from_rows()
        self._save_draft("recalc")
        self._status.showMessage(message)

    def _ask_recalc_source(self):
        """Спрашивает у пользователя источник данных для пересчёта сметы.

        Вызывается, когда в ячейках сметы есть локальные правки норм расхода
        или цен. Пользователь выбирает, заменить ли их данными справочника
        или сохранить свои значения.

        Returns:
            str: ``"reference"`` — брать нормы и цены из справочника,
                ``"local"`` — использовать локальные правки,
                ``"cancel"`` — отменить пересчёт.
        """
        msg = QMessageBox(self)
        msg.setWindowTitle("Пересчёт сметы")
        msg.setIcon(QMessageBox.Icon.Question)
        msg.setText(
            "В ячейках сметы есть локальные правки норм расхода или цен.\n\n"
            "Откуда брать расход и цены при пересчёте?"
        )
        btn_reference = msg.addButton("Из справочника", QMessageBox.ButtonRole.AcceptRole)
        btn_local = msg.addButton("Использовать локальные правки", QMessageBox.ButtonRole.ActionRole)
        btn_cancel = msg.addButton("Отмена", QMessageBox.ButtonRole.RejectRole)
        msg.setDefaultButton(btn_local)
        msg.exec()

        clicked = msg.clickedButton()
        if clicked == btn_reference:
            return "reference"
        if clicked == btn_local:
            return "local"
        return "cancel"

    def _clear_smeta(self):
        """Очищает смету полностью после подтверждения пользователем.

        Сбрасываются строки сметы, разделы и название; старое состояние
        сохраняется в undo-стек, поэтому очистку можно отменить.
        """
        if QMessageBox.question(self, "Подтверждение", "Очистить всю смету?",
                                 QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
                                 QMessageBox.StandardButton.No) != QMessageBox.StandardButton.Yes:
            return
        self._push_undo_state()
        self.smeta_rows = []
        self.sections = []
        self.smeta_title = "Смета"
        self._smeta_local_edits = False
        self.title_edit.setText(self.smeta_title)
        self._update_table_from_rows()
        self._update_totals()
        self._save_draft("row_add_delete")
        # Смета очищена — привязываем её к активной базе и снимаем блокировку.
        self._rebind_smeta_to_db()
        self._status.showMessage("Смета очищена")

    # =======================================================================
    # Обновление таблицы и итогов
    # =======================================================================
    def _update_table_from_rows(self):
        """Отрисовывает self.smeta_rows в таблице сметы.

        Каждой ячейке в UserRole сохраняется вся строка целиком — это
        используется обработчиками редактирования. Строки оформляются по типу:
        раздел — фиолетовый фон, работа — жёлтый фон и полужирный шрифт,
        материал — обычный шрифт, итог — синий фон и полужирный шрифт.
        В конце пересчитываются итоги.
        """
        self.smeta_table.setRowCount(len(self.smeta_rows))
        for r_idx, row in enumerate(self.smeta_rows):
            for c_idx in range(len(CALC_HEADERS)):
                val = row[c_idx] if c_idx < len(row) else ""
                ra = c_idx in (COL_NUM, COL_COST1, COL_COST2, COL_NORM1, COL_NORM2,
                               COL_VOL1, COL_VOL2, COL_PRICE1, COL_PRICE2)
                item = _cell(val, ra)
                item.setData(Qt.ItemDataRole.UserRole, list(row))
                self.smeta_table.setItem(r_idx, c_idx, item)

            name = str(row[1]).strip() if len(row) > 1 else ""
            if is_section(name):
                bg = QColor(225, 190, 231)
                for c in range(len(CALC_HEADERS)):
                    it = self.smeta_table.item(r_idx, c)
                    if it: it.setBackground(bg)
            elif is_work(name):
                bg = QColor(255, 242, 204)
                for c in range(len(CALC_HEADERS)):
                    it = self.smeta_table.item(r_idx, c)
                    if it:
                        it.setBackground(bg)
                        it.setFont(QFont(FONT_FAMILY, FONT_SIZE, QFont.Weight.Bold))
            elif is_material(name):
                for c in range(len(CALC_HEADERS)):
                    it = self.smeta_table.item(r_idx, c)
                    if it:
                        it.setFont(QFont(FONT_FAMILY, FONT_SIZE, QFont.Weight.Normal))
            elif is_total(name):
                bg = QColor(189, 215, 238)
                for c in range(len(CALC_HEADERS)):
                    it = self.smeta_table.item(r_idx, c)
                    if it:
                        it.setBackground(bg)
                        it.setFont(QFont(FONT_FAMILY, FONT_SIZE, QFont.Weight.Bold))

        self._update_totals()

    def _update_totals(self):
        """Обновляет строку итогов: суммы В1 и В2 с доп. расходами, экономию и её %.

        Итоги считаются так же, как в экспортируемом Excel: к суммам узлов
        («ИТОГО ПО УЗЛУ») прибавляются накладные, подъёмные механизмы, вывоз
        мусора и бетононасос. В процентах показывается доля экономии В1
        (ранее выводилась доля В2 от В1 — подпись «Экономия» вводила в заблуждение).
        """
        t1, t2 = compute_grand_totals(self.smeta_rows)
        t1 = round(t1 + self.extra_overhead1 + self.extra_lifting1 +
                   self.extra_trash1 + self.extra_betonopump1, 2)
        t2 = round(t2 + self.extra_overhead2 + self.extra_lifting2 +
                   self.extra_trash2 + self.extra_betonopump2, 2)
        savings = round(t1 - t2, 2)
        savings_pct = (savings / t1 * 100.0) if t1 > 0 else 0.0
        self.lbl_total1.setText(f"Итого В1: {t1:,.2f} руб.")
        self.lbl_total2.setText(f"Итого В2: {t2:,.2f} руб.")
        self.lbl_savings.setText(f"Экономия: {savings:,.2f} руб. ({savings_pct:.1f}%)")

    # =======================================================================
    # Редактирование ячеек
    # =======================================================================
    def _on_cell_double_click(self, row, col):
        """Открывает диалог редактирования ячейки таблицы сметы.

        Поведение зависит от типа строки: для раздела меняется его название
        (изменение попадает и в self.sections), для работы — любые
        редактируемые колонки, для материала — только нормы расхода и цены
        (EDITABLE_WORK / EDITABLE_MAT). Строки итогов не редактируются.

        Args:
            row (int): Номер строки сметы.
            col (int): Номер колонки (см. константы COL_*).

        Любое принятое изменение сохраняет undo-состояние, пересобирает
        смету (rebuild_smeta), обновляет таблицу и черновик.
        """
        if row < 0 or row >= len(self.smeta_rows):
            return
        if not self._check_smeta_editable():
            return
        row_data = list(self.smeta_rows[row])
        name = str(row_data[1]).strip()

        if is_section(name):
            try:
                new_name, ok = QInputDialog.getText(self, "Редактирование раздела",
                                                 "Название раздела:",
                                                 QLineEdit.EchoMode.Normal,
                                                 clean_name(name))
                if ok and new_name:
                    self._push_undo_state()
                    idx = self.sections.index(clean_name(name)) if clean_name(name) in self.sections else -1
                    if idx >= 0:
                        self.sections[idx] = new_name
                    row_data[1] = f"{SECTION_PREFIX}{new_name}"
                    self.smeta_rows[row] = tuple(row_data)
                    # Синхронизируем список на случай, если раздела в нём не было.
                    self._sync_sections_from_rows()
                    self._update_table_from_rows()
                    self._save_draft("cell_edit")
                return
            except Exception:
                # Неудача
                logger.exception("Не удалось редактировать название раздела двойным кликом: %s", name)

        editable = EDITABLE_WORK if is_work(name) else (EDITABLE_MAT if is_material(name) else set())
        if not editable or col not in editable:
            return

        cur = row_data[col]
        cur_str = str(cur).replace(",", ".") if cur else "0"
        try:
            cur_num = float(cur_str)
        except (ValueError, TypeError):
            cur_num = 0.0

        decimals = 3 if col in (COL_NORM1, COL_NORM2, COL_VOL1, COL_VOL2) else 2
        val, ok = QInputDialog.getDouble(self, "Редактирование",
                                          f"Значение ({CALC_HEADERS[col]}):",
                                          cur_num, 0.0, 99999999, decimals)
        if ok:
            self._push_undo_state()
            row_data[col] = round(val, 3) if col in (COL_NORM1, COL_NORM2, COL_VOL1, COL_VOL2) else round(val, 2)
            # Правка нормы расхода или цены — это локальное изменение, которое
            # может расходиться со справочником. Запоминаем, чтобы при пересчёте
            # предложить пользователю выбор источника данных.
            if col in (COL_NORM1, COL_NORM2, COL_PRICE1, COL_PRICE2):
                self._smeta_local_edits = True
            self.smeta_rows[row] = tuple(row_data)
            self.smeta_rows = rebuild_smeta(self.smeta_rows)
            self._update_table_from_rows()
            self._save_draft("cell_edit")
            self._status.showMessage(f"Изменено: {CALC_HEADERS[col]} = {val}")

    # =======================================================================
    # Контекстное меню
    # =======================================================================
    def _show_table_context_menu(self, pos):
        """Показывает контекстное меню таблицы сметы.

        Пункты: копировать/вставить значение, удалить выделенные строки,
        создать раздел выше/ниже выделенной строки. Пункты создания разделов
        добавляются только при наличии выделения и остаются неактивными,
        если вставка раздела в этом месте разрушила бы блок работы.

        Args:
            pos: Позиция курсора в координатах вьюпорта таблицы.
        """
        menu = QMenu(self)
        act_copy = QAction("📋 Копировать", self)
        act_copy.triggered.connect(self._copy_cell)
        menu.addAction(act_copy)
        act_paste = QAction("📌 Вставить", self)
        act_paste.triggered.connect(self._paste_cell)
        menu.addAction(act_paste)
        menu.addSeparator()
        act_delete = QAction("🗑 Удалить", self)
        act_delete.triggered.connect(self._delete_selected_rows)
        menu.addAction(act_delete)

        # Пункты создания разделов
        sel = self._smeta_table_selection.selectedRows()
        if sel:
            r = sel[0].row()
            if 0 <= r < len(self.smeta_rows):
                row_name = str(self.smeta_rows[r][1]).strip()

                # «Создать раздел выше» — можно в начале сметы, над работой, над разделом, над итогом
                can_insert_above = self._can_insert_section_above(r)
                act_above = QAction("📑 Создать раздел выше", self)
                act_above.setEnabled(can_insert_above)
                act_above.triggered.connect(lambda: self._create_section_above(r))
                menu.addAction(act_above)

                # «Создать раздел ниже» — можно после раздела, после работы (без материалов), после итога
                can_insert_below = self._can_insert_section_below(r)
                act_below = QAction("📑 Создать раздел ниже", self)
                act_below.setEnabled(can_insert_below)
                act_below.triggered.connect(lambda: self._create_section_below(r))
                menu.addAction(act_below)

        menu.exec(self._smeta_viewport.mapToGlobal(pos))

    def _can_insert_section_above(self, row: int) -> bool:
        """Проверяет, можно ли вставить раздел выше строки.

        Можно в начале сметы, над строкой раздела, над строкой работы,
        над строкой ИТОГО ПО УЗЛУ.
        Нельзя в середине блока работы (над материалом).
        """
        if row < 0 or row >= len(self.smeta_rows):
            return False

        name = str(self.smeta_rows[row][1]).strip()

        # Начало сметы — всегда можно
        if row == 0:
            return True

        # Над разделом, работой, итогом — можно
        if is_section(name) or is_work(name) or is_total(name):
            return True

        # Над материалом — нельзя (середина блока)
        return False

    def _can_insert_section_below(self, row: int) -> bool:
        """Проверяет, можно ли вставить раздел ниже строки.

        Можно после раздела, после итога, после работы (если за ней нет
        материалов — работа без материалов или последний блок).
        Нельзя после материала (середина блока).
        """
        if row < 0 or row >= len(self.smeta_rows):
            return False

        name = str(self.smeta_rows[row][1]).strip()

        # После раздела или итога — всегда можно
        if is_section(name) or is_total(name):
            return True

        # После работы — можно только если за ней нет материалов
        if is_work(name):
            next_row = row + 1
            # Если это последняя строка — можно
            if next_row >= len(self.smeta_rows):
                return True
            next_name = str(self.smeta_rows[next_row][1]).strip()
            # Если следующая строка — раздел, итог или конец — можно
            if not is_material(next_name):
                return True
            # Если следующая — материал, значит работа с материалами — нельзя
            return False

        # После материала — нельзя (середина блока)
        return False

    def _sync_sections_from_rows(self):
        """Синхронизирует ``self.sections`` со строками сметы.

        Список разделов в диалоге «Разделы» берётся из ``self.sections``,
        поэтому любое вставка/удаление/переименование строки-раздела должно
        обновлять его: иначе раздел, созданный через контекстное меню,
        не попадал в список и не мог быть удалён.

        Порядок элементов соответствует порядку строк в смете.
        """
        self.sections = [
            clean_name(str(r[1]).strip())
            for r in self.smeta_rows
            if is_section(str(r[1]).strip())
        ]

    def _create_section(self, row, delta):
        """Создаёт новый раздел сметы выше или ниже указанной строки.

        Args:
            row (int): Номер строки сметы, относительно которой вставляется раздел.
            delta (int): Смещение вставки: 0 — выше строки, 1 — ниже строки.
        """
        if not self._check_smeta_editable():
            return
        name, ok = QInputDialog.getText(
            self, "Новый раздел",
            "Название нового раздела:",
            QLineEdit.EchoMode.Normal,
            "",
            flags=Qt.WindowType.Window,
            inputMethodHints=Qt.InputMethodHint.ImhNone,
        )
        if not ok or not name.strip():
            return

        self._push_undo_state()
        section_row = ("", f"{SECTION_PREFIX}{name.strip()}", "", "", "", "", "", "", "", "", "")
        self.smeta_rows.insert(row + delta, section_row)
        self.smeta_rows = rebuild_smeta(self.smeta_rows)
        self._sync_sections_from_rows()
        self._update_table_from_rows()
        self._save_draft("section_create")
        pos = "выше" if delta == 0 else "ниже"
        self._status.showMessage(f"Раздел создан {pos} строки {row + 1}")

    def _create_section_above(self, row: int):
        """Создаёт новый раздел выше указанной строки."""
        self._create_section(row, 0)

    def _create_section_below(self, row: int):
        """Создаёт новый раздел ниже указанной строки."""
        self._create_section(row, 1)

    def _copy_cell(self):
        """Запоминает значение выделенной ячейки сметы для последующей вставки.

        Без выделения и для строк, вышедших за пределы self.smeta_rows,
        ничего не делает.
        """
        sel = self.smeta_table.selectedItems()
        if not sel:
            return
        r, c = sel[0].row(), sel[0].column()
        if r < 0 or r >= len(self.smeta_rows):
            return
        self.copied_value = self.smeta_rows[r][c] if c < len(self.smeta_rows[r]) else None
        self.copied_row = r
        self._status.showMessage("Значение скопировано")

    def _paste_cell(self):
        """Вставляет запомненное значение в выделенную ячейку и пересчитывает смету.

        Ничего не делает, если копирование ещё не выполнялось или нет
        корректного выделения. Перед вставкой состояние кладётся в undo-стек.
        """
        if self.copied_value is None:
            return
        if not self._check_smeta_editable():
            return
        # Копировать можно только числовое значение: иначе проверка числа
        # ниже отклоняла бы и нормальные строки (названия и т.п.).
        if _parse_number_or_none(self.copied_value) is None:
            self._status.showMessage(
                "Скопировать можно только числовое значение")
            return
        sel = self.smeta_table.selectedItems()
        if not sel:
            return
        r, c = sel[0].row(), sel[0].column()
        if r < 0 or r >= len(self.smeta_rows) or c >= len(CALC_HEADERS):
            return
        # Вставка разрешена только в редактируемые колонки строки: номер,
        # название, ед. изм., стоимость и строки ИТОГО/РАЗДЕЛ не вставляются.
        target_name = str(self.smeta_rows[r][1]).strip()
        editable = (EDITABLE_WORK if is_work(target_name)
                    else (EDITABLE_MAT if is_material(target_name) else set()))
        if c not in editable:
            self._status.showMessage(
                "Вставка в эту колонку недоступна для выбранной строки")
            return
        # Копированное значение должно быть числом: «1e», «1e10» и подобный
        # ввод не принимается, иначе в ячейку попадает 10000000000.00.
        num = _parse_number_or_none(self.copied_value)
        if num is None:
            self._status.showMessage(
                "Запомненное значение не является числом — вставка отменена")
            return
        # Проверка undo-состояния выполняется до записи в смету.
        self._push_undo_state()
        row_data = list(self.smeta_rows[r])
        row_data[c] = num
        # Вставка нормы расхода или цены в строку работы/материала — локальное
        # изменение, учитываемое при выборе источника данных в пересчёте.
        if (is_work(target_name) or is_material(target_name)) and \
                c in (COL_NORM1, COL_NORM2, COL_PRICE1, COL_PRICE2):
            self._smeta_local_edits = True
        self.smeta_rows[r] = tuple(row_data)
        self.smeta_rows = rebuild_smeta(self.smeta_rows)
        self._update_table_from_rows()
        self._save_draft("paste_value")

    def _delete_selected_rows(self):
        """Удаляет выделенные строки из сметы с пересчётом.

        Если выделена работа — удаляются также все её материалы и строка
        «ИТОГО ПО УЗЛУ». Если выделен только материал — удаляется только он.
        Разделы и итоговые строки удаляются по отдельности.
        """
        selected = {idx.row() for idx in self._smeta_table_selection.selectedRows()}
        if not selected:
            return
        if not self._check_smeta_editable():
            return

        self._push_undo_state()

        # Расширяем набор: для каждой выделенной работы добавляем её материалы и итог
        to_delete = set(selected)
        for row in sorted(selected):
            if row >= len(self.smeta_rows):
                continue
            name = str(self.smeta_rows[row][1]).strip()
            if is_work(name):
                r = row + 1
                while r < len(self.smeta_rows):
                    rname = str(self.smeta_rows[r][1]).strip()
                    if is_material(rname):
                        to_delete.add(r)
                        r += 1
                    elif is_total(rname):
                        to_delete.add(r)
                        break
                    else:
                        break

        # Удаляем строки с конца, чтобы не сбивать индексы
        for row in sorted(to_delete, reverse=True):
            if row < len(self.smeta_rows):
                self.smeta_rows.pop(row)

        self.smeta_rows = rebuild_smeta(self.smeta_rows)
        # Удаляем строки-разделы — значит, список разделов тоже обновляем.
        self._sync_sections_from_rows()
        self._update_table_from_rows()
        self._save_draft("row_add_delete")
        self._status.showMessage(f"Удалено строк: {len(to_delete)}")

    # =======================================================================
    # Доп. расходы — таблица
    # =======================================================================
    def _update_extra_table(self):
        """Заполняет таблицу дополнительных расходов значениями из переменных экземпляра.

        Синхронизирует отображение таблицы extra_table с текущими значениями
        всех статей доп. расходов (накладные, подъёмные, вывоз мусора, бетононасос).
        Вызывается при загрузке черновика, импорте из Excel и восстановлении состояния.

        Сигналы таблицы блокируются: программная установка текста иначе
        порождала cellChanged → _on_extra_table_changed → лишний push в
        undo-стек и очистку redo-стека (Ctrl+Y переставал работать).
        """
        self.extra_table.blockSignals(True)
        try:
            _item(self.extra_table, 0, 1).setText(f"{self.extra_overhead1:.2f}")
            _item(self.extra_table, 0, 2).setText(f"{self.extra_overhead2:.2f}")
            _item(self.extra_table, 1, 1).setText(f"{self.extra_lifting1:.2f}")
            _item(self.extra_table, 1, 2).setText(f"{self.extra_lifting2:.2f}")
            _item(self.extra_table, 2, 1).setText(f"{self.extra_trash1:.2f}")
            _item(self.extra_table, 2, 2).setText(f"{self.extra_trash2:.2f}")
            _item(self.extra_table, 3, 1).setText(f"{self.extra_betonopump1:.2f}")
            _item(self.extra_table, 3, 2).setText(f"{self.extra_betonopump2:.2f}")
        finally:
            self.extra_table.blockSignals(False)

    def _on_extra_table_changed(self, row, col):
        """Слот, вызываемый при изменении ячейки таблицы дополнительных расходов.

        Считывает все значения из таблицы extra_table в соответствующие переменные
        экземпляра, затем сохраняет черновик и пересчитывает итоговые суммы.

        Args:
            row (int): индекс изменённой строки (не используется, читаются все строки).
            col (int): индекс изменённой колонки (не используется, читаются все колонки).
        """
        self._push_undo_state()
        self.extra_overhead1 = to_float(_item(self.extra_table, 0, 1).text())
        self.extra_overhead2 = to_float(_item(self.extra_table, 0, 2).text())
        self.extra_lifting1 = to_float(_item(self.extra_table, 1, 1).text())
        self.extra_lifting2 = to_float(_item(self.extra_table, 1, 2).text())
        self.extra_trash1 = to_float(_item(self.extra_table, 2, 1).text())
        self.extra_trash2 = to_float(_item(self.extra_table, 2, 2).text())
        self.extra_betonopump1 = to_float(_item(self.extra_table, 3, 1).text())
        self.extra_betonopump2 = to_float(_item(self.extra_table, 3, 2).text())
        self._save_draft("extra_change")
        self._update_totals()

    def _on_extra_cell_double_click(self, row, col):
        """Обрабатывает двойной клик по ячейке таблицы дополнительных расходов.

        Создаёт временный QDoubleSpinBox, позиционированный поверх ячейки,
        для удобного редактирования числовых значений. При завершении редактирования
        сохраняет значение в ячейку: setText сам порождает cellChanged,
        ручной emit не нужен (он давал второй push в undo-стек).

        Args:
            row (int): строка ячейки.
            col (int): колонка ячейки (0 — текстовое поле, игнорируется).
        """
        if col == 0:
            return  # текстовое поле — не редактируем
        current_text = _item(self.extra_table, row, col).text()
        current_val = to_float(current_text)

        spin = QDoubleSpinBox(self)
        spin.setRange(0, 99999999)
        spin.setDecimals(2)
        spin.setValue(current_val)
        spin.setFixedWidth(140)
        spin.setAlignment(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)

        # Позиционируем spin над ячейкой.
        # У QTableWidget нет cellRect(), но есть visualRect() — он возвращает
        # QRect ячейки в координатах вьюпорта (для ячеек без содержимого
        # visualItemRect() вернул бы пустой прямоугольник).
        rect = self.extra_table.visualRect(self._extra_model.index(row, col))
        header_h = self._extra_hheader.height()
        viewport = self._extra_viewport
        pos = self.extra_table.mapToGlobal(viewport.pos() + rect.topLeft())

        spin.move(pos.x(), pos.y() + header_h - 2)
        spin.show()
        spin.raise_()

        # Защита от двойного срабатывания: editingFinished может прийти
        # дважды (Enter + потеря фокуса), а второй раз cellChanged привёл бы
        # к лишнему push в undo-стек и очистке redo.
        finished = False

        def on_spin_finished():
            """Завершает редактирование: записывает значение и удаляет spinbox.

            setText() на разблокированной таблице уже порождает cellChanged →
            _on_extra_table_changed (push undo + сохранение). Ручной emit
            не нужен — он давал бы второй push в undo-стек.
            """
            nonlocal finished
            if finished:
                return
            finished = True
            val = spin.value()
            _item(self.extra_table, row, col).setText(f"{val:.2f}")
            spin.deleteLater()

        spin.editingFinished.connect(on_spin_finished)

    # =======================================================================
    # Действия
    # =======================================================================
    def _new_smeta(self):
        """Создаёт новую смету через диалог выбора способа.

        Пользователю предлагаются три варианта: пустая смета, смета из базы
        данных или отмена (при отмене или закрытии диалога ничего не меняется).
        При выборе «Смета из базы данных» в смету добавляются все работы
        справочника с объёмом 1. Предыдущее состояние сохраняется в undo-стек.
        """
        msg = QMessageBox(self)
        msg.setWindowTitle("Новая смета")
        msg.setText(
            "Как создать новую смету?\n\n"
            "Текущая смета будет заменена (можно отменить через Ctrl+Z)."
        )
        msg.setIcon(QMessageBox.Icon.Question)
        btn_empty = msg.addButton("Пустая смета", QMessageBox.ButtonRole.AcceptRole)
        btn_from_db = msg.addButton("Смета из базы данных", QMessageBox.ButtonRole.ActionRole)
        btn_cancel = msg.addButton("Отмена", QMessageBox.ButtonRole.RejectRole)
        msg.setDefaultButton(btn_empty)
        msg.exec()

        clicked = msg.clickedButton()
        if clicked is None or clicked == btn_cancel:
            return

        rows = []
        works_count = 0
        if clicked == btn_from_db:
            if self.db_mgr is None:
                QMessageBox.warning(self, "Ошибка", "Нет соединения с базой данных.")
                return
            works_df = self.db_mgr.get_works()
            if works_df is None or works_df.empty:
                QMessageBox.warning(self, "Ошибка", "В справочнике нет работ.")
                return
            for work_name in works_df['name'].astype(str).str.strip():
                if not work_name:
                    continue
                block = build_work_block(work_name, 1.0, None, len(rows) + 1, self.db_mgr)
                if block:
                    rows.extend(block)
                    works_count += 1

        self._push_undo_state()
        self.smeta_rows = rows
        self.sections = []
        self.smeta_title = "Смета"
        self._smeta_local_edits = False
        self.extra_overhead1 = self.extra_overhead2 = 0.0
        self.extra_lifting1 = self.extra_lifting2 = 0.0
        self.extra_trash1 = self.extra_trash2 = 0.0
        self.extra_betonopump1 = self.extra_betonopump2 = 0.0
        self.title_edit.setText(self.smeta_title)
        self.extra_table.blockSignals(True)
        try:
            self._update_extra_table()
        finally:
            self.extra_table.blockSignals(False)
        self._update_table_from_rows()
        self._save_draft("row_add_delete")
        # Новая смета собрана по активной базе — снимаем блокировку.
        self._rebind_smeta_to_db()
        if clicked == btn_from_db:
            self._status.showMessage(f"Создана смета из базы данных (работ: {works_count})")
        else:
            self._status.showMessage("Создана пустая смета")
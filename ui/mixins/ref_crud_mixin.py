# -*- coding: utf-8 -*-
"""
ui/mixins/ref_crud_mixin.py — CRUD-логика справочника главного окна.

Общие операции для работ и материалов (заполнение таблицы, фильтрация,
добавление/обновление/удаление, правка ячеек) и управление связями
«работа → материал».
"""
from PyQt6.QtWidgets import QTableWidgetItem, QMessageBox, QInputDialog
from PyQt6.QtCore import Qt

from smeta_core import to_float, apply_price_koeff
from ui.common import _cell, _item, _series_value, _parse_number_or_none, _restore_item_text


class RefCrudMixin:
    """CRUD работ, материалов и связей справочника."""

    # =======================================================================
    # РАБОТЫ И МАТЕРИАЛЫ: общие операции
    # =======================================================================
    def _fill_ref_table(self, table, df):
        """Заполняет таблицу справочника строками DataFrame.

        Сигналы таблицы на время заполнения отключаются, чтобы программная
        установка ячеек не вызвала сохранение изменений в БД.

        Args:
            table (QTableWidget): таблица «Работы» или «Материалы».
            df (pandas.DataFrame): данные справочника (get_works/get_materials).
        """
        table.blockSignals(True)
        table.setRowCount(len(df))
        # i — позиция строки таблицы, row — строка DataFrame (Series).
        # У iterrows() индекс выводится как Hashable, а setItem() требует int,
        # поэтому перебираем по позиционному диапазону, а строку берём через iloc.
        for i in range(len(df)):
            row = df.iloc[i]
            item_id = QTableWidgetItem(str(int(row['id'])))
            item_id.setFlags(item_id.flags() & ~Qt.ItemFlag.ItemIsEditable)
            table.setItem(i, 0, item_id)
            table.setItem(i, 1, QTableWidgetItem(str(row['name'])))
            table.setItem(i, 2, QTableWidgetItem(str(row['unit'])))
            table.setItem(i, 3, _cell(row['price_1'], True))
            table.setItem(i, 4, _cell(row['price_2'], True))
        table.blockSignals(False)

    def _refresh_works_table(self):
        """Перезаполняет таблицу работ данными из текущей базы."""
        self._fill_ref_table(self.works_table, self._db.get_works())

    def _filter_works(self):
        """Скрывает строки таблицы работ, не содержащие текст из поля поиска.

        Поиск регистронезависимый и выполняется по подстроке названия работы;
        пустая строка поиска показывает все записи.
        """
        q = self.works_filter_edit.text().strip().lower()
        for i in range(self.works_table.rowCount()):
            item = self.works_table.item(i, 1)
            if item:
                self.works_table.setRowHidden(i, bool(q and q not in item.text().lower()))

    def _on_works_double_click(self, row, col):
        """Переносит данные работы из таблицы в форму редактирования.

        Args:
            row (int): Номер строки таблицы (позиция, не id записи).
            col (int): Номер столбца — не используется.
        """
        df = self._db.get_works()
        if df.empty or row < 0 or row >= len(df):
            return
        rd = df.iloc[row]  # позиция строки таблицы соответствует позиции в df
        self.ref_work_name.setText(str(rd['name']))
        self.ref_work_unit.setText(str(rd['unit']))
        self.ref_work_price1.setValue(float(rd['price_1']))
        self.ref_work_price2.setValue(float(rd['price_2']))

    def _on_ref_item_changed(self, item, kind):
        """Сохраняет изменения ячейки таблицы справочника (работ или материалов).

        Цена В1 и В2 проверяются на число: нечисловой или пустой ввод
        отклоняется, прежнее значение восстанавливается. При правке цены В2,
        если цена В1 пустая или равна нулю, цена В1 автоматически
        подставляется как В2 * koeff (коэффициент из настроек) и обновляется
        в таблице. Явно введённый 0 в цену В1 сохраняется.

        Args:
            item (QTableWidgetItem): изменённая ячейка.
            kind (str): «work» — работы, «material» — материалы.
        """
        row = item.row()
        col = item.column()
        if col == 0:
            return  # ID не редактируется
        is_work = kind == "work"
        if is_work:
            table = self.works_table
            df = self._db.get_works()
            update = self._db.update_work
            koeff = self.koeff_work
        else:
            table = self.materials_table
            df = self._db.get_materials()
            update = self._db.update_material
            koeff = self.koeff_material
        if df.empty or row >= len(df):
            return
        rec_id = int(df.iloc[row]['id'])
        val = item.text().strip()

        try:
            if col == 1:
                if val:
                    if is_work:
                        old_name = str(df.iloc[row]['name']).strip()
                        update(rec_id, name=val)
                        if val != old_name:
                            self._status.showMessage(
                                f"Работа переименована: {old_name} → {val}. "
                                "В уже добавленных блоках сметы имя не изменилось")
                    else:
                        update(rec_id, name=val)
            elif col == 2:
                update(rec_id, unit=val)
            elif col == 3:
                num = _parse_number_or_none(val)
                if num is None:
                    old = f"{float(df.iloc[row]['price_1']):.2f}"
                    _restore_item_text(table, row, col, old)
                    self._status.showMessage(
                        "Цена В1 должна быть числом — значение восстановлено")
                    return
                # Явно введённый 0 сохраняем как 0: автоподстановка В1 от В2
                # не должна переписывать намеренное значение пользователя.
                price1 = num
                update(rec_id, price_1=price1)
                # Форматируем отображение
                table.blockSignals(True)
                _item(table, row, col).setText(f"{price1:.2f}")
                table.blockSignals(False)
            elif col == 4:
                num = _parse_number_or_none(val)
                if num is None:
                    old = f"{float(df.iloc[row]['price_2']):.2f}"
                    _restore_item_text(table, row, col, old)
                    self._status.showMessage(
                        "Цена В2 должна быть числом — значение восстановлено")
                    return
                price2 = num
                price1 = to_float(_item(table, row, 3).text())
                new_price1 = apply_price_koeff(price1, price2, koeff)
                update(rec_id, price_2=price2)
                table.blockSignals(True)
                _item(table, row, col).setText(f"{price2:.2f}")
                if new_price1 != price1:
                    update(rec_id, price_1=new_price1)
                    _item(table, row, 3).setText(f"{new_price1:.2f}")
                table.blockSignals(False)
            self._db.flush()
            if is_work:
                self._refresh_works_combo()
                self._refresh_link_works_combo()
        except Exception as e:
            self._status.showMessage(f"Ошибка сохранения: {e}")

    def _on_work_item_changed(self, item):
        """Обработчик правки ячейки таблицы работ."""
        self._on_ref_item_changed(item, "work")

    def _on_material_item_changed(self, item):
        """Обработчик правки ячейки таблицы материалов."""
        self._on_ref_item_changed(item, "material")

    def _ref_form_fields(self, kind):
        """Возвращает таблицу и виджеты формы справочника для kind.

        Args:
            kind (str): «work» — работы, «material» — материалы.

        Returns:
            tuple: (таблица, поле названия, поле ед. изм., цена В1, цена В2).
        """
        if kind == "work":
            return (self.works_table, self.ref_work_name, self.ref_work_unit,
                    self.ref_work_price1, self.ref_work_price2)
        return (self.materials_table, self.ref_mat_name, self.ref_mat_unit,
                self.ref_mat_price1, self.ref_mat_price2)

    def _add_ref(self, kind):
        """Добавляет работу или материал из формы в базу.

        Если цена В1 пустая или равна нулю, а цена В2 задана, цена В1
        подставляется как В2 * koeff (коэффициент из настроек). Пустое
        название отклоняется с предупреждением.
        """
        _, name_edit, unit_edit, price1_spin, price2_spin = self._ref_form_fields(kind)
        is_work = kind == "work"
        name = name_edit.text().strip()
        unit = unit_edit.text().strip()
        p1 = price1_spin.value()
        p2 = price2_spin.value()
        if not name:
            QMessageBox.warning(
                self, "Ошибка",
                f"Введите название {'работы' if is_work else 'материала'}.")
            return
        koeff = self.koeff_work if is_work else self.koeff_material
        p1 = apply_price_koeff(p1, p2, koeff)
        if is_work:
            self._db.add_work(name, unit, p1, p2)
            self._refresh_works_table()
            self._refresh_works_combo()
            self._refresh_link_works_combo()
            self._status.showMessage(f"Добавлена работа: {name}")
        else:
            self._db.add_material(name, unit, p1, p2)
            self._refresh_materials_table()
            self._status.showMessage(f"Добавлен материал: {name}")
        self._clear_ref_fields(kind)

    def _update_ref(self, kind):
        """Обновляет выбранную работу или материал значениями из формы.

        Если цена В1 пустая или равна нулю, а цена В2 задана, цена В1
        подставляется как В2 * koeff (коэффициент из настроек). Если строка
        не выбрана или название не заполнено, показывается предупреждение и
        изменения не вносятся.
        """
        table, name_edit, unit_edit, price1_spin, price2_spin = self._ref_form_fields(kind)
        is_work = kind == "work"
        row = table.currentRow()
        if row < 0:
            QMessageBox.warning(
                self, "Ошибка",
                f"Выберите {'работу' if is_work else 'материал'}.")
            return
        df = self._db.get_works() if is_work else self._db.get_materials()
        if df.empty or row >= len(df):
            return
        rec_id = int(df.iloc[row]['id'])
        old_name = str(df.iloc[row]['name']).strip() if is_work else ""
        name = name_edit.text().strip()
        if not name:
            QMessageBox.warning(
                self, "Ошибка",
                f"Введите название {'работы' if is_work else 'материала'}.")
            return
        koeff = self.koeff_work if is_work else self.koeff_material
        p1 = apply_price_koeff(price1_spin.value(), price2_spin.value(), koeff)
        if is_work:
            self._db.update_work(rec_id, name=name, unit=unit_edit.text().strip(),
                                 price_1=p1, price_2=price2_spin.value())
            self._db.flush()
            self._refresh_works_table()
            self._refresh_works_combo()
            self._refresh_link_works_combo()
            if name != old_name:
                # Блоки сметы хранят имя работы как текст: переименование в
                # справочнике их не обновляет — предупреждаем пользователя.
                self._status.showMessage(
                    f"Работа переименована: {old_name} → {name}. "
                    "В уже добавленных блоках сметы имя не изменилось — "
                    "используйте «Пересчитать» или добавьте работу заново")
            else:
                self._status.showMessage(f"Обновлена работа: {name}")
        else:
            self._db.update_material(rec_id, name=name, unit=unit_edit.text().strip(),
                                     price_1=p1, price_2=price2_spin.value())
            self._refresh_materials_table()
            self._status.showMessage(f"Обновлён материал: {name}")

    def _delete_ref(self, kind):
        """Удаляет выбранную работу или материал после подтверждения.

        Вместе с работой удаляются привязанные к ней материалы.
        """
        table, *_ = self._ref_form_fields(kind)
        is_work = kind == "work"
        row = table.currentRow()
        if row < 0:
            QMessageBox.warning(
                self, "Ошибка",
                f"Выберите {'работу' if is_work else 'материал'}.")
            return
        df = self._db.get_works() if is_work else self._db.get_materials()
        if df.empty or row >= len(df):
            return
        name = df.iloc[row]['name']
        rec_id = int(df.iloc[row]['id'])
        question = (f'Удалить работу "{name}" и все привязанные материалы?'
                    if is_work else f'Удалить материал "{name}"?')
        if QMessageBox.question(self, "Подтверждение", question,
                                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
                                QMessageBox.StandardButton.No) != QMessageBox.StandardButton.Yes:
            return
        if is_work:
            self._db.delete_work(rec_id)
            self._refresh_works_table()
            self._refresh_works_combo()
            self._refresh_link_works_combo()
            self._status.showMessage(f"Удалена работа: {name}")
        else:
            self._db.delete_material(rec_id)
            self._refresh_materials_table()
            self._status.showMessage(f"Удалён материал: {name}")

    def _clear_ref_fields(self, kind):
        """Очищает форму справочника: название, ед. изм. и обе цены."""
        _, name_edit, unit_edit, price1_spin, price2_spin = self._ref_form_fields(kind)
        name_edit.clear()
        unit_edit.clear()
        price1_spin.setValue(0)
        price2_spin.setValue(0)

    def _add_work(self):
        """Добавляет работу из формы в базу и обновляет таблицы и списки."""
        self._add_ref("work")

    def _update_work(self):
        """Обновляет выбранную в таблице работу значениями из формы."""
        self._update_ref("work")

    def _delete_work(self):
        """Удаляет выбранную в таблице работу вместе со всеми её связями."""
        self._delete_ref("work")

    def _clear_ref_work_fields(self):
        """Очищает форму работы: название, единицу измерения и обе цены."""
        self._clear_ref_fields("work")

    # =======================================================================
    # МАТЕРИАЛЫ: refresh, filter, CRUD
    # =======================================================================
    def _refresh_materials_table(self):
        """Перезаполняет таблицу материалов данными из текущей базы."""
        self._fill_ref_table(self.materials_table, self._db.get_materials())

    def _filter_materials(self):
        """Скрывает строки таблицы материалов, не содержащие текст из поля поиска."""
        q = self.materials_filter_edit.text().strip().lower()
        for i in range(self.materials_table.rowCount()):
            item = self.materials_table.item(i, 1)
            if item:
                self.materials_table.setRowHidden(i, bool(q and q not in item.text().lower()))

    def _on_materials_double_click(self, row, col):
        """Переносит данные материала из строки таблицы в форму редактирования.

        Args:
            row (int): Номер строки таблицы (позиция, а не id записи).
            col (int): Номер колонки (не используется).
        """
        df = self._db.get_materials()
        if df.empty or row < 0 or row >= len(df):
            return
        rd = df.iloc[row]  # позиция строки таблицы соответствует позиции в df
        self.ref_mat_name.setText(str(rd['name']))
        self.ref_mat_unit.setText(str(rd['unit']))
        self.ref_mat_price1.setValue(float(rd['price_1']))
        self.ref_mat_price2.setValue(float(rd['price_2']))

    def _add_material(self):
        """Добавляет материал из формы в базу и очищает форму."""
        self._add_ref("material")

    def _update_material(self):
        """Обновляет выбранный в таблице материал значениями из формы."""
        self._update_ref("material")

    def _delete_material(self):
        """Удаляет выбранный в таблице материал после подтверждения пользователем."""
        self._delete_ref("material")

    def _clear_ref_mat_fields(self):
        """Очищает форму материала: название, единицу измерения и обе цены."""
        self._clear_ref_fields("material")

    # =======================================================================
    # СВЯЗИ
    # =======================================================================
    def _current_link_work(self):
        """Возвращает название работы, выбранной в списке вкладки «Связи».

        Returns:
            str: название выбранной работы («» — если ничего не выбрано).
        """
        row = self.links_works_table.currentRow()
        if row < 0:
            selected = self.links_works_table.selectedItems()
            if not selected:
                return ""
            row = selected[0].row()
        item = self.links_works_table.item(row, 0)
        return item.text().strip() if item else ""

    def _refresh_link_works_combo(self):
        """Обновляет список работ в левой панели вкладки «Связи».

        Текущий выбор сохраняется, если такая работа ещё присутствует
        в справочнике и проходит фильтр; иначе выбирается первая работа.
        """
        cur = self._current_link_work()
        df = self._db.get_works()
        works = []
        if not df.empty:
            for i in range(len(df)):
                row = df.iloc[i]
                unit = str(row['unit']).strip()
                if unit.lower() in ("nan", "none"):
                    unit = ""
                works.append({'name': str(row['name']), 'unit': unit})
        self._link_works = works
        self._fill_link_works_table(cur)

    def _filter_link_works(self, _text=None):
        """Фильтрует список работ вкладки «Связи» по подстроке названия.

        Args:
            _text (str): текст поиска (берётся из поля, а не из сигнала).
        """
        self._fill_link_works_table(self._current_link_work())

    def _fill_link_works_table(self, select_name):
        """Заполняет таблицу списка работ с учётом фильтра и выбором.

        Args:
            select_name (str): название работы, которую нужно выбрать после
                заполнения. Если такой работы в отфильтрованном списке нет,
                выбирается первая строка.
        """
        q = self.link_work_filter.text().strip().lower()
        works = [w for w in self._link_works
                 if not q or q in w['name'].lower()]
        table = self.links_works_table
        table.blockSignals(True)
        table.setRowCount(len(works))
        for i, w in enumerate(works):
            item_name = QTableWidgetItem(w['name'])
            item_name.setFlags(item_name.flags() & ~Qt.ItemFlag.ItemIsEditable)
            table.setItem(i, 0, item_name)
            item_unit = QTableWidgetItem(w['unit'])
            item_unit.setFlags(item_unit.flags() & ~Qt.ItemFlag.ItemIsEditable)
            table.setItem(i, 1, item_unit)
        selected_row = -1
        if select_name:
            for i, w in enumerate(works):
                if w['name'].strip() == select_name:
                    selected_row = i
                    break
        if selected_row < 0 and works:
            selected_row = 0
        if selected_row >= 0:
            table.setCurrentCell(selected_row, 0)
            table.selectRow(selected_row)
        else:
            table.clearSelection()
        table.blockSignals(False)
        self._on_link_work_selected()

    def _on_link_work_selected(self):
        """Обрабатывает выбор работы в списке вкладки «Связи».

        Обновляет заголовок с названием и единицей измерения работы и
        перезаполняет таблицу связей материалами выбранной работы.
        """
        self._update_link_work_unit()
        self._refresh_links_table()

    def _update_link_work_unit(self):
        """Показывает название и единицу измерения выбранной работы.

        Для пустого выбора или отсутствующей в справочнике работы выводится
        прочерк. Поля нередактируемые (QLabel).
        """
        wn = self._current_link_work()
        self.link_work_name_label.setText(wn if wn else "—")
        unit = ""
        if wn:
            work = self._db.get_work_by_name(wn)
            if work is not None:
                unit = str(work['unit']).strip()
                if unit.lower() in ("nan", "none"):
                    unit = ""
        self.link_work_unit_label.setText(unit if unit else "—")

    def _refresh_links_table(self):
        """Перезаполняет таблицу связей материалами выбранной работы.

        Строки таблицы: название материала, единица измерения, норма расхода
        В1/В2, цена В1/В2 и флаг округления объёма вверх. Пустой выбор работы
        или отсутствующая в базе работа дают пустую таблицу.
        """
        self.links_table.blockSignals(True)
        wn = self._current_link_work()
        if not wn:
            self.links_table.setRowCount(0)
            self.links_table.blockSignals(False)
            return
        wd = self._db.get_work_with_materials(wn)
        if wd is None:
            self.links_table.setRowCount(0)
            self.links_table.blockSignals(False)
            return
        mats = wd['materials']
        self.links_table.setRowCount(len(mats))
        for i, m in enumerate(mats):
            item_name = QTableWidgetItem(m['name'])
            item_name.setFlags(item_name.flags() & ~Qt.ItemFlag.ItemIsEditable)
            self.links_table.setItem(i, 0, item_name)
            item_unit = QTableWidgetItem(m['unit'])
            item_unit.setFlags(item_unit.flags() & ~Qt.ItemFlag.ItemIsEditable)
            self.links_table.setItem(i, 1, item_unit)
            self.links_table.setItem(i, 2, _cell(m['consumption_1'], True))
            self.links_table.setItem(i, 3, _cell(m['consumption_2'], True))
            self.links_table.setItem(i, 4, _cell(m['price_1'], True))
            self.links_table.setItem(i, 5, _cell(m['price_2'], True))
            item_round = QTableWidgetItem()
            item_round.setFlags(item_round.flags() & ~Qt.ItemFlag.ItemIsEditable | Qt.ItemFlag.ItemIsUserCheckable)
            item_round.setCheckState(Qt.CheckState.Checked if m.get('round_up', False) else Qt.CheckState.Unchecked)
            self.links_table.setItem(i, 6, item_round)
        self.links_table.blockSignals(False)

    def _on_link_item_changed(self, item):
        """Сохраняет изменения ячейки таблицы связей в БД.

        Колонки 2-3 (расход) сохраняются в связь work_materials.
        Колонки 4-5 (цена) сохраняются в карточку материала. Нечисловой или
        пустой ввод отклоняется, прежнее значение восстанавливается. При правке
        цены В2, если цена В1 пустая или равна нулю, цена В1 автоматически
        подставляется как В2 * koeff_price (коэффициент из настроек).
        Колонка 6 (чекбокс) — округление объёма вверх до целого.
        """
        row = item.row()
        col = item.column()
        if col in (0, 1):
            return

        wn = self._current_link_work()
        mn = _item(self.links_table, row, 0).text() if self.links_table.item(row, 0) else ""
        if not wn or not mn:
            return

        work = self._db.get_work_by_name(wn)
        mat = self._db.get_material_by_name(mn)
        if work is None or mat is None:
            return

        work_id = int(_series_value(work, 'id'))
        mat_id = int(_series_value(mat, 'id'))

        try:
            if col == 6:
                # Чекбокс округления
                round_up = item.checkState() == Qt.CheckState.Checked
                cons1 = to_float(_item(self.links_table, row, 2).text())
                cons2 = to_float(_item(self.links_table, row, 3).text())
                self._db.add_work_material_link(work_id, mat_id, cons1, cons2, round_up)
                self._db.flush()
                self._status.showMessage(f"Округление {'вкл' if round_up else 'выкл'}: {mn}")
                return

            val = _parse_number_or_none(item.text())
            if val is None:
                # Нечисловой/пустой ввод: не пишем в БД, восстанавливаем
                # прежнее значение из базы и предупреждаем пользователя.
                old_link = None
                if col in (2, 3):
                    wm = self._db.get_work_with_materials(wn)
                    if wm:
                        for m in wm.get('materials', []):
                            if m.get('name') == mn:
                                old_link = m
                                break
                if col in (2, 3) and old_link is not None:
                    key = 'consumption_1' if col == 2 else 'consumption_2'
                    _restore_item_text(self.links_table, row, col,
                                       f"{float(old_link[key]):.3f}")
                elif col in (4, 5) and old_link is not None:
                    key = 'price_1' if col == 4 else 'price_2'
                    _restore_item_text(self.links_table, row, col,
                                       f"{float(old_link[key]):.2f}")
                self._status.showMessage(
                    "Значение должно быть числом — изменение отменено")
                return

            if col == 2:
                self._db.add_work_material_link(work_id, mat_id, val,
                                                    to_float(_item(self.links_table, row, 3).text()))
            elif col == 3:
                self._db.add_work_material_link(work_id, mat_id,
                                                    to_float(_item(self.links_table, row, 2).text()), val)
            elif col == 4:
                # Явно введённый 0 сохраняем как 0 (см. _on_work_item_changed).
                self._db.update_material(mat_id, price_1=val)
            elif col == 5:
                price1 = to_float(_item(self.links_table, row, 4).text())
                new_price1 = apply_price_koeff(price1, val, self.koeff_material)
                self._db.update_material(mat_id, price_2=val)
                if new_price1 != price1:
                    self._db.update_material(mat_id, price_1=new_price1)
                    self.links_table.blockSignals(True)
                    _item(self.links_table, row, 4).setText(f"{new_price1:.2f}")
                    self.links_table.blockSignals(False)

            # Форматируем отображение
            self.links_table.blockSignals(True)
            item.setText(f"{val:.2f}" if col in (4, 5) else f"{val:.3f}")
            self.links_table.blockSignals(False)

            self._db.flush()
        except Exception as e:
            self._status.showMessage(f"Ошибка сохранения: {e}")

    def _add_link(self):
        """Добавляет связь работа→материал через серию диалогов выбора.

        Последовательно запрашивается материал, затем нормы расхода для
        вариантов 1 и 2. Отмена любого диалога прерывает добавление.
        """
        wn = self._current_link_work()
        if not wn:
            QMessageBox.warning(self, "Ошибка", "Выберите работу.")
            return
        df = self._db.get_materials()
        if df.empty:
            QMessageBox.warning(self, "Ошибка", "Нет материалов в справочнике.")
            return
        mat_names = df['name'].tolist()
        mat_name, ok = QInputDialog.getItem(self, "Выбор материала", "Материал:", mat_names, 0, False)
        if not ok:
            return
        work = self._db.get_work_by_name(wn)
        mat = self._db.get_material_by_name(mat_name)
        if work is None or mat is None:
            QMessageBox.critical(self, "Ошибка", "Не найдена работа или материал.")
            return
        c1, ok1 = QInputDialog.getDouble(self, "Расход В1", "Норма расхода В1:", 0.0, 0, 999999, 3)
        if not ok1:
            return
        c2, ok2 = QInputDialog.getDouble(self, "Расход В2", "Норма расхода В2:", 0.0, 0, 999999, 3)
        if not ok2:
            return
        self._db.add_work_material_link(int(_series_value(work, 'id')), int(_series_value(mat, 'id')), c1, c2)
        self._refresh_links_table()
        self._status.showMessage(f"Связь: {wn} → {mat_name}")

    def _remove_link(self):
        """Удаляет связь между выбранной работой и материалом из строки таблицы."""
        row = self.links_table.currentRow()
        if row < 0:
            QMessageBox.warning(self, "Ошибка", "Выберите связь.")
            return
        wn = self._current_link_work()
        mn = _item(self.links_table, row, 0).text() if self.links_table.item(row, 0) else ""
        if not wn or not mn:
            return
        work = self._db.get_work_by_name(wn)
        mat = self._db.get_material_by_name(mn)
        if work is None or mat is None:
            return
        self._db.remove_work_material_link(int(_series_value(work, 'id')), int(_series_value(mat, 'id')))
        self._refresh_links_table()
        self._status.showMessage(f"Связь удалена: {wn} → {mn}")
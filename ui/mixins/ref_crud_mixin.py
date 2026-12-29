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
    # Идентификаторы записей: id берём из таблицы, а не из позиции строки
    # =======================================================================
    @staticmethod
    def _ref_row_id(table, row: int):
        """Возвращает id записи, сохранённый в строке таблицы (колонка 0).

        Брать id как ``df.iloc[row]['id']`` нельзя: между заполнением таблицы
        и правкой ячейки кэш мог быть перезагружен (опрос внешних изменений,
        правка в другой вкладке), и позиция строки указывает уже на другую
        запись. Id хранится в UserRole и дублируется текстом колонки 0.

        Returns:
            int | None: id записи или None, если строка/ячейка недоступна.
        """
        if row < 0:
            return None
        item = table.item(row, 0)
        if item is None:
            return None
        data = item.data(Qt.ItemDataRole.UserRole)
        if isinstance(data, int):
            return data
        try:
            return int(item.text())
        except (TypeError, ValueError):
            return None

    @staticmethod
    def _ref_record_by_id(df, rec_id):
        """Возвращает запись справочника по id (не по позиции в таблице).

        Returns:
            pd.Series | None: запись или None, если её уже нет в кэше.
        """
        if df is None or df.empty or rec_id is None:
            return None
        match = df[df['id'] == rec_id]
        return match.iloc[0] if not match.empty else None

    def _refresh_ref_table(self, is_work: bool):
        """Перезаполняет таблицу работ или материалов (после устаревания строки)."""
        if is_work:
            self._refresh_works_table()
        else:
            self._refresh_materials_table()

    def _link_row_ids(self, row: int):
        """Возвращает пару (work_id, material_id) строки таблицы связей.

        Ids сохраняются в UserRole ячейки колонки 0 при заполнении таблицы.
        Поиск по названию ненадёжен: работу/материал могли переименовать
        в справочнике уже после того, как таблица связей была заполнена.

        Returns:
            tuple[int, int] | None: пара id или None, если строка устарела.
        """
        item = self.links_table.item(row, 0)
        if item is None:
            return None
        data = item.data(Qt.ItemDataRole.UserRole)
        if isinstance(data, dict) and 'work_id' in data and 'material_id' in data:
            return int(data['work_id']), int(data['material_id'])
        return None

    def _current_link_work_id(self):
        """Возвращает id работы, выбранной в левой панели вкладки «Связи»."""
        row = self.links_works_table.currentRow()
        if row < 0:
            selected = self.links_works_table.selectedItems()
            if not selected:
                return None
            row = selected[0].row()
        return self._ref_row_id(self.links_works_table, row)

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
            item_id.setData(Qt.ItemDataRole.UserRole, int(row['id']))
            table.setItem(i, 0, item_id)
            # str(None) дал бы в таблице текст "None" — нормализуем к пустой строке.
            table.setItem(i, 1, QTableWidgetItem("" if row['name'] is None else str(row['name'])))
            table.setItem(i, 2, QTableWidgetItem("" if row['unit'] is None else str(row['unit'])))
            table.setItem(i, 3, _cell(row['price_1'], True, 2))
            table.setItem(i, 4, _cell(row['price_2'], True, 2))
        table.blockSignals(False)

    def _refresh_works_table(self):
        """Перезаполняет таблицу работ данными из текущей базы."""
        if self.db_mgr is None:
            self.works_table.setRowCount(0)
            return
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

        Запись определяется по id из строки таблицы, а не по позиции:
        позиция могла разойтись с кэшем после внешнего обновления.
        """
        if self.db_mgr is None:
            return
        rec_id = self._ref_row_id(self.works_table, row)
        rec = self._ref_record_by_id(self._db.get_works(), rec_id)
        if rec is None:
            return
        unit = rec['unit']
        self.ref_work_name.setText(str(rec['name']))
        self.ref_work_unit.setText("" if unit is None else str(unit))
        self.ref_work_price1.setValue(to_float(rec['price_1']))
        self.ref_work_price2.setValue(to_float(rec['price_2']))

    def _on_ref_item_changed(self, item, kind):
        """Сохраняет изменения ячейки таблицы справочника (работ или материалов).

        Id записи берётся из колонки 0 самой таблицы, а прежние значения —
        из записи кэша, найденной по этому id (не по номеру строки и не по
        соседней ячейке): кэш мог быть перезагружен между заполнением
        таблицы и правкой, и позиция строки уже указывает на другую запись.

        Цена В1 и В2 проверяются на число: нечисловой или пустой ввод
        отклоняется, прежнее значение восстанавливается. При правке цены В2,
        если цена В1 пустая или равна нулю, цена В1 автоматически
        подставляется как В2 * koeff. Явно введённый 0 в цену В1 сохраняется.

        Args:
            item (QTableWidgetItem): изменённая ячейка.
            kind (str): «work» — работы, «material» — материалы.
        """
        row = item.row()
        col = item.column()
        if col == 0:
            return  # ID не редактируется
        if self.db_mgr is None:
            return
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
        rec_id = self._ref_row_id(table, row)
        rec = self._ref_record_by_id(df, rec_id)
        if rec is None:
            # Запись удалена или кэш перезагружен — строка таблицы устарела.
            self._refresh_ref_table(is_work)
            self._status.showMessage(
                "Справочник изменился — таблица обновлена, повторите правку")
            return
        old_name = str(rec['name']).strip()
        val = item.text().strip()
        try:
            if col == 1:
                if not val:
                    # Пустое название не сохраняем: колонка name в БД NOT NULL.
                    _restore_item_text(table, row, col, old_name)
                    self._status.showMessage(
                        "Название не может быть пустым — значение восстановлено")
                    return
                update(rec_id, name=val)
                if is_work and val != old_name:
                    self._status.showMessage(
                        f"Работа переименована: {old_name} → {val}. "
                        "В уже добавленных блоках сметы имя не изменилось")
            elif col == 2:
                update(rec_id, unit=val)
            elif col == 3:
                num = _parse_number_or_none(val)
                if num is None:
                    _restore_item_text(table, row, col,
                                       f"{to_float(rec['price_1']):.2f}")
                    self._status.showMessage(
                        "Цена В1 должна быть числом — значение восстановлено")
                    return
                # Явно введённый 0 сохраняем как 0.
                update(rec_id, price_1=num)
                table.blockSignals(True)
                _item(table, row, col).setText(f"{num:.2f}")
                table.blockSignals(False)
            elif col == 4:
                num = _parse_number_or_none(val)
                if num is None:
                    _restore_item_text(table, row, col,
                                       f"{to_float(rec['price_2']):.2f}")
                    self._status.showMessage(
                        "Цена В2 должна быть числом — значение восстановлено")
                    return
                price2 = num
                # Прежнюю В1 берём из записи, а не из соседней ячейки:
                # отображение могло устареть.
                price1 = to_float(rec['price_1'])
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
            elif col in (1, 2, 3, 4):
                # Любое изменение материала (название, ед. изм., цены)
                # отражается в таблице «Связи». Без обновления при
                # переименовании (col 1) в строке связей остаётся старое имя:
                # get_material_by_name(mn) → None → правка молча теряется.
                self._refresh_links_table()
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
        if self.db_mgr is None:
            QMessageBox.warning(
                self, "База данных",
                "База данных не открыта.\n\n"
                "Создайте новую базу или откройте существующую на вкладке "
                "«Справочник» (кнопки «Новая база» / «Открыть базу...»).")
            return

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

        Запись определяется по id из выбранной строки таблицы (не по её
        позиции в кэше). Если цена В1 пустая или равна нулю, а В2 задана,
        В1 подставляется как В2 * koeff.
        """
        table, name_edit, unit_edit, price1_spin, price2_spin = self._ref_form_fields(kind)
        is_work = kind == "work"
        if self.db_mgr is None:
            QMessageBox.warning(self, "База данных", "База данных не открыта.")
            return
        rec_id = self._ref_row_id(table, table.currentRow())
        if rec_id is None:
            QMessageBox.warning(
                self, "Ошибка",
                f"Выберите {'работу' if is_work else 'материал'}.")
            return
        df = self._db.get_works() if is_work else self._db.get_materials()
        rec = self._ref_record_by_id(df, rec_id)
        if rec is None:
            self._refresh_ref_table(is_work)
            QMessageBox.warning(
                self, "Ошибка",
                "Запись уже удалена или изменена другим пользователем — "
                "таблица обновлена.")
            return
        old_name = str(rec['name']).strip()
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
            # Название/ед. изм./цены материала видны и в таблице «Связи» —
            # без обновления там остаётся устаревшая строка.
            self._refresh_links_table()
            self._status.showMessage(f"Обновлён материал: {name}")

    def _delete_ref(self, kind):
        """Удаляет выбранную работу или материал после подтверждения.

        Запись определяется по id из выбранной строки таблицы. Вместе
        с работой каскадом удаляются её связи с материалами.
        """
        table, *_ = self._ref_form_fields(kind)
        is_work = kind == "work"
        if self.db_mgr is None:
            QMessageBox.warning(self, "База данных", "База данных не открыта.")
            return
        rec_id = self._ref_row_id(table, table.currentRow())
        if rec_id is None:
            QMessageBox.warning(
                self, "Ошибка",
                f"Выберите {'работу' if is_work else 'материал'}.")
            return
        df = self._db.get_works() if is_work else self._db.get_materials()
        rec = self._ref_record_by_id(df, rec_id)
        if rec is None:
            self._refresh_ref_table(is_work)
            QMessageBox.warning(self, "Ошибка",
                                "Запись уже удалена — таблица обновлена.")
            return
        name = str(rec['name'])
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
            # Связи удалённого материала каскадно убраны из БД — обновляем
            # таблицу «Связи», иначе она показывает уже несуществующую строку.
            self._refresh_links_table()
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
        if self.db_mgr is None:
            self.materials_table.setRowCount(0)
            return
        self._fill_ref_table(self.materials_table, self._db.get_materials())

    def _filter_materials(self):
        """Скрывает строки таблицы материалов, не содержащие текст из поля поиска."""
        q = self.materials_filter_edit.text().strip().lower()
        for i in range(self.materials_table.rowCount()):
            item = self.materials_table.item(i, 1)
            if item:
                self.materials_table.setRowHidden(i, bool(q and q not in item.text().lower()))

    def _on_materials_double_click(self, row, col):
        """Переносит данные материала из строки таблицы в форму редактирования."""
        if self.db_mgr is None:
            return
        rec_id = self._ref_row_id(self.materials_table, row)
        rec = self._ref_record_by_id(self._db.get_materials(), rec_id)
        if rec is None:
            return
        unit = rec['unit']
        self.ref_mat_name.setText(str(rec['name']))
        self.ref_mat_unit.setText("" if unit is None else str(unit))
        self.ref_mat_price1.setValue(to_float(rec['price_1']))
        self.ref_mat_price2.setValue(to_float(rec['price_2']))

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

        Текущий выбор сохраняется по id работы: при переименовании, а также
        при добавлении/удалении другой работы выделение не сбрасывается на
        первую строку (сравнение по имени этого не гарантировало).
        """
        if self.db_mgr is None:
            self._link_works = []
            self._fill_link_works_table(None)
            return
        cur_id = self._current_link_work_id()
        df = self._db.get_works()
        works = []
        if not df.empty:
            for i in range(len(df)):
                row = df.iloc[i]
                unit = str(row['unit']).strip()
                if unit.lower() in ("nan", "none"):
                    unit = ""
                works.append({'id': int(row['id']),
                              'name': str(row['name']), 'unit': unit})
        self._link_works = works
        self._fill_link_works_table(cur_id)

    def _filter_link_works(self, _text=None):
        """Фильтрует список работ вкладки «Связи» по подстроке названия.

        Args:
            _text (str): текст поиска (берётся из поля, а не из сигнала).
        """
        self._fill_link_works_table(self._current_link_work_id())

    def _fill_link_works_table(self, select_id):
        """Заполняет таблицу списка работ с учётом фильтра и выбором.

        Args:
            select_id (int | None): id работы, которую нужно выбрать после
                заполнения. Если такой работы в отфильтрованном списке нет
                (удалена или не проходит фильтр), выбирается первая строка.
        """
        q = self.link_work_filter.text().strip().lower()
        works = [w for w in self._link_works
                 if not q or q in w['name'].lower()]
        table = self.links_works_table
        table.blockSignals(True)
        table.setRowCount(len(works))
        for i, w in enumerate(works):
            item_name = QTableWidgetItem("" if w['name'] is None else str(w['name']))
            item_name.setFlags(item_name.flags() & ~Qt.ItemFlag.ItemIsEditable)
            item_name.setData(Qt.ItemDataRole.UserRole, int(w['id']))
            table.setItem(i, 0, item_name)
            item_unit = QTableWidgetItem("" if w['unit'] is None else str(w['unit']))
            item_unit.setFlags(item_unit.flags() & ~Qt.ItemFlag.ItemIsEditable)
            table.setItem(i, 1, item_unit)
        selected_row = -1
        if select_id is not None:
            for i, w in enumerate(works):
                if int(w['id']) == int(select_id):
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
        if wn and self.db_mgr is not None:
            work = self._db.get_work_by_name(wn)
            if work is not None:
                unit = str(work['unit']).strip()
                if unit.lower() in ("nan", "none"):
                    unit = ""
        self.link_work_unit_label.setText(unit if unit else "—")

    def _refresh_links_table(self):
        """Перезаполняет таблицу связей материалами выбранной работы.

        В UserRole ячейки колонки 0 сохраняется пара (work_id, material_id):
        обработчик правки работает по id, а не по названиям, которые могут
        измениться в справочнике уже после заполнения таблицы.
        """
        self.links_table.blockSignals(True)
        wn = self._current_link_work()
        if not wn or self.db_mgr is None:
            self.links_table.setRowCount(0)
            self.links_table.blockSignals(False)
            return
        wd = self._db.get_work_with_materials(wn)
        if wd is None:
            self.links_table.setRowCount(0)
            self.links_table.blockSignals(False)
            return
        work_id = int(_series_value(wd['work'], 'id'))
        mats = wd['materials']
        self.links_table.setRowCount(len(mats))
        for i, m in enumerate(mats):
            item_name = QTableWidgetItem("" if m['name'] is None else str(m['name']))
            item_name.setFlags(item_name.flags() & ~Qt.ItemFlag.ItemIsEditable)
            item_name.setData(Qt.ItemDataRole.UserRole,
                              {'work_id': work_id,
                               'material_id': int(m['material_id'])})
            self.links_table.setItem(i, 0, item_name)
            item_unit = QTableWidgetItem("" if m['unit'] is None else str(m['unit']))
            item_unit.setFlags(item_unit.flags() & ~Qt.ItemFlag.ItemIsEditable)
            self.links_table.setItem(i, 1, item_unit)
            self.links_table.setItem(i, 2, _cell(m['consumption_1'], True, 3))
            self.links_table.setItem(i, 3, _cell(m['consumption_2'], True, 3))
            self.links_table.setItem(i, 4, _cell(m['price_1'], True, 2))
            self.links_table.setItem(i, 5, _cell(m['price_2'], True, 2))
            item_round = QTableWidgetItem()
            item_round.setFlags(item_round.flags() & ~Qt.ItemFlag.ItemIsEditable | Qt.ItemFlag.ItemIsUserCheckable)
            item_round.setCheckState(Qt.CheckState.Checked if m.get('round_up', False) else Qt.CheckState.Unchecked)
            self.links_table.setItem(i, 6, item_round)
        self.links_table.blockSignals(False)

    def _on_link_item_changed(self, item):
        """Сохраняет изменения ячейки таблицы связей в БД.

        Работа и материал определяются по id, сохранённым в строке таблицы,
        а не по названиям: имя могло измениться в справочнике после
        заполнения таблицы, и поиск по нему молча терял правку.

        Колонки 2-3 (расход) сохраняются в связь work_materials, колонки
        4-5 (цена) — в карточку материала. Нечисловой ввод отклоняется,
        прежнее значение восстанавливается. Колонка 6 — округление вверх.
        """
        row = item.row()
        col = item.column()
        if col in (0, 1):
            return
        if self.db_mgr is None:
            return
        ids = self._link_row_ids(row)
        if ids is None:
            self._refresh_links_table()
            return
        work_id, mat_id = ids
        work = self._ref_record_by_id(self._db.get_works(), work_id)
        mat = self._ref_record_by_id(self._db.get_materials(), mat_id)
        if work is None or mat is None:
            self._refresh_links_table()
            self._status.showMessage(
                "Справочник изменился — таблица связей обновлена")
            return
        work_name = str(work['name'])
        mat_name = str(mat['name'])
        try:
            if col == 6:
                round_up = item.checkState() == Qt.CheckState.Checked
                cons1 = to_float(_item(self.links_table, row, 2).text())
                cons2 = to_float(_item(self.links_table, row, 3).text())
                self._db.add_work_material_link(work_id, mat_id, cons1, cons2, round_up)
                self._db.flush()
                self._status.showMessage(
                    f"Округление {'вкл' if round_up else 'выкл'}: {mat_name}")
                return
            val = _parse_number_or_none(item.text())
            if val is None:
                # Нечисловой/пустой ввод: не пишем в БД, восстанавливаем
                # прежнее значение (связь ищем по material_id, не по имени).
                old_link = None
                wm = self._db.get_work_with_materials(work_name)
                if wm:
                    for m in wm.get('materials', []):
                        if m.get('material_id') == mat_id:
                            old_link = m
                            break
                if old_link is not None:
                    if col in (2, 3):
                        key = 'consumption_1' if col == 2 else 'consumption_2'
                        _restore_item_text(self.links_table, row, col,
                                           f"{to_float(old_link[key]):.3f}")
                    elif col in (4, 5):
                        key = 'price_1' if col == 4 else 'price_2'
                        _restore_item_text(self.links_table, row, col,
                                           f"{to_float(old_link[key]):.2f}")
                self._status.showMessage(
                    "Значение должно быть числом — изменение отменено")
                return
            if col == 2:
                # Флаг округления сохраняем: add_work_material_link
                # перезаписывает связь целиком.
                round_up = _item(self.links_table, row, 6).checkState() == Qt.CheckState.Checked
                self._db.add_work_material_link(
                    work_id, mat_id, val,
                    to_float(_item(self.links_table, row, 3).text()), round_up)
            elif col == 3:
                round_up = _item(self.links_table, row, 6).checkState() == Qt.CheckState.Checked
                self._db.add_work_material_link(
                    work_id, mat_id,
                    to_float(_item(self.links_table, row, 2).text()), val, round_up)
            elif col == 4:
                self._db.update_material(mat_id, price_1=val)
            elif col == 5:
                # Прежнюю В1 берём из записи, а не из ячейки таблицы.
                price1 = to_float(_series_value(mat, 'price_1'))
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
            if col in (4, 5):
                # Цена материала изменена через «Связи» — обновляем таблицу
                # «Материалы»: иначе там останется устаревшая В1, и следующая
                # правка В2 в «Материалах» прочитает её через to_float и
                # apply_price_koeff перезапишет актуальную В1.
                self._refresh_materials_table()
                # Перезаполнение таблицы снимает скрытие строк фильтра —
                # возвращаем активный фильтр, чтобы вид не расходился
                # с полем поиска.
                self._filter_materials()
        except Exception as e:
            self._status.showMessage(f"Ошибка сохранения: {e}")

    def _add_link(self):
        """Добавляет связь работа→материал через серию диалогов выбора.

        Работа берётся по id из левой панели и проверяется в справочнике:
        её могли удалить в другой копии программы, а INSERT с несуществующим
        work_id упал бы на FOREIGN KEY — необработанное исключение в слоте
        PyQt6 аварийно завершает приложение. Флаг округления существующей
        связи сохраняется (round_up=None в менеджере).
        """
        if self.db_mgr is None:
            QMessageBox.warning(self, "База данных", "База данных не открыта.")
            return
        work_id = self._current_link_work_id()
        if work_id is None:
            QMessageBox.warning(self, "Ошибка", "Выберите работу.")
            return
        work = self._ref_record_by_id(self._db.get_works(), work_id)
        if work is None:
            self._refresh_link_works_combo()
            QMessageBox.warning(
                self, "Ошибка",
                "Работа удалена или изменена другим пользователем — "
                "список работ обновлён, выберите работу заново.")
            return
        df = self._db.get_materials()
        if df.empty:
            QMessageBox.warning(self, "Ошибка", "Нет материалов в справочнике.")
            return
        mat_names = [str(n).strip() for n in df['name'].tolist()
                     if n is not None and str(n).strip()]
        if not mat_names:
            QMessageBox.warning(self, "Ошибка", "Нет материалов с корректным названием.")
            return
        mat_name, ok = QInputDialog.getItem(self, "Выбор материала", "Материал:", mat_names, 0, False)
        if not ok:
            return
        mat = self._db.get_material_by_name(mat_name)
        if mat is None:
            QMessageBox.critical(self, "Ошибка", "Материал не найден в справочнике.")
            return
        mat_id = int(_series_value(mat, 'id'))
        c1, ok1 = QInputDialog.getDouble(self, "Расход В1", "Норма расхода В1:", 0.0, 0, 999999, 3)
        if not ok1:
            return
        c2, ok2 = QInputDialog.getDouble(self, "Расход В2", "Норма расхода В2:", 0.0, 0, 999999, 3)
        if not ok2:
            return
        existed = self._db.has_work_material_link(work_id, mat_id)
        self._db.add_work_material_link(work_id, mat_id, c1, c2)
        self._refresh_links_table()
        self._status.showMessage(
            f"Связь {'обновлена' if existed else 'добавлена'}: {mat_name}")

    def _remove_link(self):
        """Удаляет связь между выбранной работой и материалом из строки таблицы."""
        if self.db_mgr is None:
            QMessageBox.warning(self, "База данных", "База данных не открыта.")
            return
        row = self.links_table.currentRow()
        if row < 0:
            QMessageBox.warning(self, "Ошибка", "Выберите связь.")
            return
        ids = self._link_row_ids(row)
        if ids is None:
            self._refresh_links_table()
            self._status.showMessage("Справочник изменился — таблица связей обновлена")
            return
        work_id, mat_id = ids
        mn = _item(self.links_table, row, 0).text()
        self._db.remove_work_material_link(work_id, mat_id)
        self._refresh_links_table()
        self._status.showMessage(f"Связь удалена: {mn}")
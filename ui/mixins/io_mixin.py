# -*- coding: utf-8 -*-
"""Экспорт и импорт сметы в Excel, восстановление справочника из листа Meta."""
import os
from datetime import datetime

from PyQt6.QtWidgets import QMessageBox, QFileDialog

from smeta_core import (
    build_work_block, rebuild_smeta, export_smeta_to_excel,
    parse_exported_sheet, parse_meta_sheet,
    apply_price_koeff, is_work, is_material, clean_name,
    SECTION_PREFIX, _meta_flag,
)
from ui.common import _series_value


class IoMixin:
    """Экспорт/импорт сметы, диалог выхода и выгрузка в Excel."""

    # =======================================================================
    # Экспорт / Импорт
    # =======================================================================
    def _export_to_excel(self):
        """Открывает диалог сохранения сметы в Excel."""
        if not self._do_export_to_excel():
            return
        self._status.showMessage("Экспорт завершён")
        QMessageBox.information(self, "Экспорт", "Смета экспортирована успешно.")

    def _import_from_excel(self):
        """Загружает смету из ранее экспортированного Excel-файла.

        Читает лист «Смета» (структура сметы) и, если он есть, служебный лист
        «Meta» — пары «работа + материал» с нормами расхода и ценами. По листу
        Meta в справочник добавляются отсутствующие работы, материалы и связи,
        поэтому блоки импортируемых работ собираются вместе с материалами.
        """
        path, _ = QFileDialog.getOpenFileName(
            self, "Выберите файл Excel", self.export_folder, "Excel (*.xlsx)"
        )
        if not path:
            return
        if self.db_mgr is None:
            QMessageBox.warning(
                self, "База данных",
                "База данных не открыта — импорт сметы невозможен.\n\n"
                "Создайте новую базу или откройте существующую на вкладке "
                "«Справочник».")
            return
        try:
            import openpyxl
            wb = openpyxl.load_workbook(path, data_only=True)
            if "Смета" not in wb.sheetnames:
                QMessageBox.warning(self, "Ошибка", "Нет листа 'Смета'.")
                return
            ws = wb["Смета"]
            values = [list(row) for row in ws.iter_rows(values_only=True)]
            parsed = parse_exported_sheet(values)
            seq = parsed['sequence']
            if not seq:
                QMessageBox.warning(self, "Ошибка", "Не удалось распознать строки сметы.")
                return

            # Справочник пополняем до сборки блоков: build_work_block берёт
            # материалы и нормы именно из него.
            meta_stats = None
            if "Meta" in wb.sheetnames:
                meta_values = [list(row) for row in wb["Meta"].iter_rows(values_only=True)]
                meta_records = parse_meta_sheet(meta_values)
                if meta_records:
                    meta_stats = self._restore_reference_from_meta(meta_records)

            self._push_undo_state()
            self.smeta_rows = []
            self.sections = []

            if parsed['title']:
                self.smeta_title = parsed['title']
            self.title_edit.setText(self.smeta_title)

            self.extra_overhead1 = self.extra_overhead2 = 0.0
            self.extra_lifting1 = self.extra_lifting2 = 0.0
            self.extra_trash1 = self.extra_trash2 = 0.0
            self.extra_betonopump1 = self.extra_betonopump2 = 0.0
            self.extra_overhead1, self.extra_overhead2 = parsed['overhead']
            self.extra_lifting1, self.extra_lifting2 = parsed['lifting']
            self.extra_trash1, self.extra_trash2 = parsed['lifting_trash']
            if 'betonopump' in parsed:
                self.extra_betonopump1, self.extra_betonopump2 = parsed['betonopump']
            self._update_extra_table()

            skipped = []
            for item in seq:
                if item[0] == 'section':
                    self.sections.append(item[1])
                    section_row = ("", f"{SECTION_PREFIX}{item[1]}", "", "", "", "", "", "", "", "", "")
                    self.smeta_rows.append(section_row)
                elif item[0] == 'work':
                    block = build_work_block(item[1], item[2], None, len(self.smeta_rows) + 1, self.db_mgr)
                    if block:
                        self.smeta_rows.extend(block)
                    elif item[1] not in skipped:
                        skipped.append(item[1])

            self.smeta_rows = rebuild_smeta(self.smeta_rows)
            self._update_table_from_rows()
            self._save_draft("import_switch")
            # Импортированная смета собрана по активной базе — снимаем блокировку.
            self._rebind_smeta_to_db()

            self._refresh_works_table()
            self._refresh_materials_table()
            self._refresh_works_combo()
            self._refresh_link_works_combo()

            self._status.showMessage(f"Импорт: {path}")
            msg = f"Смета импортирована:\n{path}"
            if meta_stats:
                w_added, m_added, l_added = meta_stats
                if w_added or m_added or l_added:
                    msg += ("\n\nПо листу Meta добавлено в справочник:\n"
                            f"  работ — {w_added}, материалов — {m_added}, связей — {l_added}")
                else:
                    msg += "\n\nЛист Meta: справочник уже содержит все связи."
            else:
                msg += "\n\nЛист Meta отсутствует — связи не восстанавливались."
            if skipped:
                shown = ", ".join(skipped[:5])
                if len(skipped) > 5:
                    shown += f" … (+{len(skipped) - 5})"
                msg += f"\n\nНет в справочнике, пропущено ({len(skipped)}): {shown}"
            QMessageBox.information(self, "Импорт", msg)
        except Exception as e:
            QMessageBox.critical(self, "Ошибка импорта", str(e))

    def _restore_reference_from_meta(self, records):
        """Пополняет справочник по служебному листу Meta.

        Добавляет отсутствующие работы и материалы и создаёт недостающие связи
        работа→материал с нормами расхода из файла. Существующие записи не
        изменяются: цены и нормы справочника остаются источником актуальных
        значений для пересчёта сметы.

        Args:
            records (list[dict]): записи, возвращённые parse_meta_sheet().

        Returns:
            tuple(int, int, int): (работ добавлено, материалов добавлено,
                связей создано).
        """
        works_added = materials_added = links_added = 0

        for rec in records:
            work_name = rec['work']
            work = self._db.get_work_by_name(work_name)
            if work is None:
                wp1 = apply_price_koeff(rec['work_price_1'], rec['work_price_2'], self.koeff_work)
                work_id = self._db.add_work(work_name, rec['work_unit'], wp1, rec['work_price_2'])
                works_added += 1
            else:
                work_id = int(_series_value(work, 'id'))

            mat_name = rec['material']
            if not mat_name:
                continue
            mat = self._db.get_material_by_name(mat_name)
            if mat is None:
                mp1 = apply_price_koeff(rec['mat_price_1'], rec['mat_price_2'], self.koeff_material)
                mat_id = self._db.add_material(mat_name, rec['mat_unit'], mp1, rec['mat_price_2'])
                materials_added += 1
            else:
                mat_id = int(_series_value(mat, 'id'))

            if self._db.has_work_material_link(work_id, mat_id):
                continue
            self._db.add_work_material_link(work_id, mat_id, rec['consumption_1'],
                                               rec['consumption_2'], rec['round_up'])
            links_added += 1

        if works_added or materials_added or links_added:
            self._db.flush()
        return works_added, materials_added, links_added

    def _show_exit_dialog(self):
        """Показывает диалог выхода с выбором действия."""
        msg = QMessageBox(self)
        msg.setWindowTitle("Выход")
        msg.setText("Выберите действие:")
        msg.setIcon(QMessageBox.Icon.Question)

        btn_save_file = msg.addButton("Сохранить в файл", QMessageBox.ButtonRole.AcceptRole)
        btn_save_draft = msg.addButton("Сохранить черновик", QMessageBox.ButtonRole.ApplyRole)
        btn_exit_no_save = msg.addButton("Выйти без сохранения", QMessageBox.ButtonRole.DestructiveRole)
        btn_cancel = msg.addButton("Отмена", QMessageBox.ButtonRole.RejectRole)

        msg.exec()

        if msg.clickedButton() == btn_save_file:
            if self._do_export_to_excel():
                self.close()
        elif msg.clickedButton() == btn_save_draft:
            if self._smeta_locked:
                QMessageBox.warning(
                    self, "Черновик не сохранён",
                    "Смета относится к другой базе данных — её черновик в папке "
                    "активной базы не сохраняется.\n\n"
                    "Используйте «Сохранить в файл», чтобы выгрузить смету в Excel.")
                return
            self._save_draft_now()
            self.close()
        elif msg.clickedButton() == btn_exit_no_save:
            # Выход без сохранения: при закрытии черновик будет откачен
            # к состоянию на момент запуска приложения.
            self._skip_draft_save_on_close = True
            self.close()

    def _do_export_to_excel(self):
        """Выполняет экспорт сметы в Excel без показа диалогов.

        Returns:
            bool: True если экспорт успешен, False если смета пуста или ошибка.
        """
        if not self.smeta_rows:
            QMessageBox.warning(self, "Ошибка", "Смета пуста.")
            return False

        os.makedirs(self.export_folder, exist_ok=True)
        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        filename = f"{self.smeta_title}_{ts}.xlsx"
        path = os.path.join(self.export_folder, filename)
        try:
            # Meta пишется в парном формате: одна строка = работа + один её материал.
            # Это позволяет при импорте восстановить связи работа→материал
            # (нормы расхода хранятся в паре). Работа без материалов — строка с "-".
            # Последний столбец — флаг округления объёма материалов вверх.
            meta_rows = []
            rows = self.smeta_rows
            n = len(rows)
            i = 0
            while i < n:
                row = rows[i]
                name = str(row[1]).strip()
                if is_work(name):
                    work_name = clean_name(name)
                    unit_w = str(row[2]).strip()
                    wp1, wp2 = row[5], row[9]
                    mats = []
                    j = i + 1
                    while j < n and is_material(str(rows[j][1]).strip()):
                        mats.append(rows[j])
                        j += 1
                    if not mats:
                        meta_rows.append([work_name, unit_w, "-", "-", "-", 0, wp1, "-", 0, wp2, 0])
                    else:
                        for m in mats:
                            round_up = 1 if (len(m) > 11 and _meta_flag(m[11])) else 0
                            meta_rows.append([work_name, unit_w, clean_name(m[1]), str(m[2]).strip(),
                                              m[3], m[5], wp1, m[7], m[9], wp2, round_up])
                    i = j
                    continue
                i += 1
            export_smeta_to_excel(
                rows=self.smeta_rows, output_path=path,
                title=self.smeta_title, meta_rows=meta_rows,
                overhead1=self.extra_overhead1, overhead2=self.extra_overhead2,
                lift1=self.extra_lifting1, lift2=self.extra_lifting2,
                trash1=self.extra_trash1, trash2=self.extra_trash2,
                betonopump1=self.extra_betonopump1, betonopump2=self.extra_betonopump2,
            )
            self._status.showMessage(f"Экспорт: {path}")
            self._smeta_unsaved = False
            return True
        except Exception as e:
            QMessageBox.critical(self, "Ошибка экспорта", str(e))
            return False

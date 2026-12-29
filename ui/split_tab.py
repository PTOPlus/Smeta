# -*- coding: utf-8 -*-
"""Вкладка «Сплит-форма (цены)» — цены ФГИС ЦС."""
from PyQt6.QtWidgets import (
    QApplication, QWidget, QVBoxLayout, QHBoxLayout, QLabel, QLineEdit,
    QComboBox, QMessageBox, QFileDialog, QHeaderView, QAbstractItemView,
    QTableView, QProgressBar, QPushButton,
)
from PyQt6.QtCore import Qt, QTimer, QUrl
from PyQt6.QtGui import QDesktopServices

from split_form import export_split_prices_to_excel, KIND_MATERIAL, KIND_MACHINE
from widgets import SplitPriceTableModel, SplitFormLoadThread
from constants import TABLE_ROW_HEIGHT, SPLIT_DEFAULT_WIDTHS

from app_logging import get_logger
logger = get_logger("app")


class SplitTabMixin:
    """Собирает вкладку «Сплит-форма (цены)» и обрабатывает загрузку/выгрузку."""

    def _create_split_prices_tab(self):
        """Собирает вкладку «Сплит-форма (цены)» справочника.

        Создаёт таблицу QTableView с моделью SplitPriceTableModel,
        поля поиска и фильтра по типу, кнопки управления.
        """
        self.split_tab = QWidget()
        layout = QVBoxLayout(self.split_tab)
        layout.setContentsMargins(4, 4, 4, 4)
        layout.setSpacing(4)

        # Панель управления
        ctrl = QHBoxLayout()

        # Фильтр по типу
        self.split_kind_combo = QComboBox()
        self.split_kind_combo.addItems(["Все", KIND_MATERIAL, KIND_MACHINE])
        self.split_kind_combo.currentTextChanged.connect(self._refresh_split_view)
        ctrl.addWidget(QLabel("Тип:"))
        ctrl.addWidget(self.split_kind_combo)

        # Поиск
        self.split_filter_edit = QLineEdit()
        self.split_filter_edit.setPlaceholderText("Поиск по названию, коду, группе...")
        self.split_filter_edit.setFixedWidth(350)
        ctrl.addWidget(QLabel("Поиск:"))
        ctrl.addWidget(self.split_filter_edit)
        ctrl.addStretch()

        # Задержка применения поиска — 47k строк фильтровать на каждое нажатие затратно
        self._split_filter_timer = QTimer(self)
        self._split_filter_timer.setSingleShot(True)
        self._split_filter_timer.setInterval(350)
        self._split_filter_timer.timeout.connect(self._refresh_split_view)
        self.split_filter_edit.textChanged.connect(self._split_filter_timer.start)

        self.split_count_label = QLabel("Записей: 0")
        self.split_count_label.setStyleSheet("color: #555;")
        ctrl.addWidget(self.split_count_label)
        layout.addLayout(ctrl)

        # Таблица с сортировкой по клику на заголовок
        self.split_table = QTableView()
        self._split_model = SplitPriceTableModel()
        self.split_table.setModel(self._split_model)
        self.split_table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.split_table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.split_table.setWordWrap(False)
        self._split_vheader = self._require(self.split_table.verticalHeader(),
                                            "Вертикальный заголовок сплит-формы")
        self._split_hheader = self._require(self.split_table.horizontalHeader(),
                                            "Горизонтальный заголовок сплит-формы")
        self._split_vheader.setVisible(False)
        self._split_vheader.setDefaultSectionSize(TABLE_ROW_HEIGHT)
        self._split_hheader.setSectionResizeMode(QHeaderView.ResizeMode.Interactive)
        self._split_hheader.setStretchLastSection(True)
        self.split_table.setAlternatingRowColors(True)
        # Сортировка по нажатию на заголовок (повторный клик — обратный порядок).
        # Обработка — в SplitPriceTableModel.sort(): сортировка DataFrame
        # вместо QSortFilterProxyModel, который на 47k строк сравнивает ячейки
        # через data() и сортирует десятки секунд.
        self.split_table.setSortingEnabled(True)
        # Начальное состояние — без сортировки (порядок файла), иначе Qt
        # ставит индикатор на первой колонке и подсвечивает её без причины.
        # setSortingEnabled(True) может успеть вызвать sort(0) — поэтому
        # дополнительно явно сбрасываем сортировку самой модели.
        self._split_hheader.setSortIndicator(-1, Qt.SortOrder.AscendingOrder)
        self._split_model.clear_sort()
        # Ширины колонок: значения по умолчанию, далее их перезапишет _load_column_widths
        for c, w in enumerate(SPLIT_DEFAULT_WIDTHS):
            self.split_table.setColumnWidth(c, w)
        self._split_hheader.sectionResized.connect(self._save_column_widths)
        layout.addWidget(self.split_table)

        # Прогресс загрузки
        prog_row = QHBoxLayout()
        self.split_progress = QProgressBar()
        self.split_progress.setFixedHeight(20)
        self.split_progress.setVisible(False)
        prog_row.addWidget(self.split_progress, 1)
        self.split_cancel_btn = QPushButton("✖ Отмена")
        self.split_cancel_btn.setFixedWidth(90)
        self.split_cancel_btn.setVisible(False)
        self.split_cancel_btn.clicked.connect(self._cancel_split_load)
        prog_row.addWidget(self.split_cancel_btn)
        layout.addLayout(prog_row)

        # Кнопки
        btn_row = QHBoxLayout()
        btn_download = QPushButton("🌐 Скачать сплит-форму с сайта ФГИС ЦС"); btn_download.clicked.connect(self._open_fgis_website)
        btn_load = QPushButton("📥 Загрузить сплит-форму"); btn_load.clicked.connect(self._load_split_form)
        btn_export = QPushButton("📤 Выгрузить в Excel"); btn_export.clicked.connect(self._export_split_prices)
        btn_clear = QPushButton("🗑 Очистить"); btn_clear.clicked.connect(self._clear_split_prices)
        btn_transfer = QPushButton("➡️ Перенести в справочник"); btn_transfer.clicked.connect(self._transfer_split_to_materials)
        btn_row.addWidget(btn_download)
        btn_row.addWidget(btn_load)
        btn_row.addWidget(btn_export)
        btn_row.addWidget(btn_clear)
        btn_row.addStretch()
        btn_row.addWidget(btn_transfer)
        layout.addLayout(btn_row)

        # Поток загрузки
        self.split_load_thread = None
        self._split_shutting_down = False

        # Первоначальное заполнение данными из текущей базы
        self._refresh_split_view()

    def _shutdown_split_load(self, timeout_ms: int = 10000) -> bool:
        """Останавливает фоновую загрузку перед закрытием окна.

        Сначала гасим обработку сигналов (иначе queued-сигнал ready придёт
        после db.close() и запишет в закрытое соединение), затем просим
        отмену и ждём. Таймаут конечный: не остановился — закрытие отменяем,
        удалять работающий QThread нельзя.
        """
        thread = getattr(self, "split_load_thread", None)
        if thread is None:
            return True
        self._split_shutting_down = True
        if thread.isRunning():
            self._status.showMessage("Остановка загрузки сплит-формы...")
            thread.cancel()
            if not thread.wait(timeout_ms):
                logger.error("Загрузка не завершилась за %d мс — закрытие отменено",
                             timeout_ms)
                self._split_shutting_down = False
                return False
        self.split_load_thread = None
        return True

    def _refresh_split_view(self):
        """Перезаполняет таблицу сплит-формы отфильтрованными данными.

        Сортировка по колонке сохраняется, ширины колонок не меняются —
        они задаются один раз (или восстанавливаются из column_widths.json).
        """
        if self.db_mgr is None:
            self._split_model.set_data(None)
            self.split_count_label.setText("Записей: 0")
            return
        query = self.split_filter_edit.text().strip()
        kind = self.split_kind_combo.currentText().strip()
        kind = kind if kind != "Все" else ""

        df = self._db.search_split_prices(query, kind)
        self._split_model.set_data(df)
        self.split_count_label.setText(f"Записей: {df.shape[0]}")

    def _open_fgis_website(self):
        """Открывает раздел «Сметные цены и индексы» сайта ФГИС ЦС в браузере.

        На странице необходимо выбрать субъект РФ, ценовую зону и квартал,
        после чего скачать файл сплит-формы кнопкой «Скачать сплит-форму».
        """
        QDesktopServices.openUrl(QUrl("https://fgiscs.minstroyrf.ru/prices"))
        self._status.showMessage(
            "Открыт сайт ФГИС ЦС. Выберите регион и квартал, скачайте сплит-форму, "
            "затем загрузите файл кнопкой «Загрузить сплит-форму»."
        )

    def _load_split_form(self):
        """Открывает диалог выбора файла и запускает загрузку в отдельном потоке."""
        if self.db_mgr is None:
            QMessageBox.warning(self, "Ошибка", "База данных не открыта.")
            return
        if self.split_load_thread is not None and self.split_load_thread.isRunning():
            QMessageBox.warning(self, "Ошибка", "Загрузка уже выполняется.")
            return

        path, _ = QFileDialog.getOpenFileName(
            self, "Выберите файл сплит-формы", self.export_folder, "Excel (*.xlsx)"
        )
        if not path:
            return

        self.split_progress.setVisible(True)
        self.split_cancel_btn.setVisible(True)
        self.split_progress.setRange(0, 0)  # индикатор ожидания до первой пачки строк
        self._status.showMessage("Загрузка сплит-формы...")

        self.split_load_thread = SplitFormLoadThread(path, self)
        self.split_load_thread.progress.connect(self._on_split_load_progress)
        self.split_load_thread.ready.connect(self._on_split_load_ready)
        self.split_load_thread.error.connect(self._on_split_load_error)
        self.split_load_thread.finished.connect(self._on_split_load_finished)
        self.split_load_thread.start()

    def _cancel_split_load(self):
        """Запрашивает отмену идущей загрузки сплит-формы."""
        if self.split_load_thread is not None and self.split_load_thread.isRunning():
            self.split_load_thread.cancel()
            self.split_cancel_btn.setEnabled(False)
            self._status.showMessage("Отмена загрузки...")

    def _on_split_load_progress(self, processed, total):
        """Обновляет прогресс-бар при чтении сплит-формы."""
        if self._split_shutting_down:
            return
        if self.split_progress.maximum() == 0:
            self.split_progress.setRange(0, max(total, 1))
        self.split_progress.setValue(processed)
        self._status.showMessage(f"Загрузка: {processed:,} из {total:,} строк")

    def _on_split_load_ready(self, records, stats):
        """Обрабатывает успешное завершение загрузки сплит-формы."""
        if self._split_shutting_down:
            return
        if stats.get('cancelled'):
            self._status.showMessage("Загрузка отменена — данные не изменены")
            return

        # Показываем пользователю, что происходит (на флешке commit может занять 7-8 сек)
        self._status.showMessage("Сохранение в базу...")
        QApplication.processEvents()

        # Инкрементальное обновление: добавление новых, обновление изменённых,
        # удаление отсутствующих в файле. Значительно быстрее полной замены
        # для больших справочников (47k+ строк).
        inc_stats = self._db.update_split_prices_incremental(records)
        self._db.save_split_prices_now()

        self._refresh_split_view()
        msg = (f"Загружено записей: {stats['imported']:,}\n"
               f"Пропущено тарифов на перевозку: {stats['transport']:,}\n"
               f"Пропущено оплаты труда: {stats['labor']:,}\n"
               f"Без цены (прочерки): {stats['no_price']:,}\n\n"
               f"Обновлено: {inc_stats['updated']}\n"
               f"Добавлено: {inc_stats['added']}\n"
               f"Удалено: {inc_stats['removed']}")
        self._status.showMessage(
            f"Сплит-форма: {stats['imported']:,} записей с НДС 22%"
        )
        QMessageBox.information(self, "Загрузка завершена", msg)

    def _on_split_load_error(self, error_msg):
        """Обработка ошибки при загрузке сплит-формы."""
        if self._split_shutting_down:
            return
        self._status.showMessage(f"Ошибка загрузки: {error_msg}")
        QMessageBox.critical(self, "Ошибка загрузки", f"Не удалось загрузить файл:\n{error_msg}")

    def _on_split_load_finished(self):
        """Завершает загрузку: скрывает прогресс и кнопку отмены.

        finished — queued-сигнал: между его отправкой и обработкой
        пользователь мог начать новую загрузку. Поэтому удаляем только
        тот объект, который передал сигнал, и только если он не работает.
        """
        if self._split_shutting_down:
            return

        self.split_progress.setVisible(False)
        self.split_cancel_btn.setVisible(False)
        self.split_cancel_btn.setEnabled(True)
        # sender() — поток, отправивший сигнал finished. Если пользователь
        # уже начал новую загрузку, в атрибуте лежит другой (работающий)
        # поток — его трогать нельзя.
        thread = self.sender()
        if thread is not None and not thread.isRunning():
            thread.deleteLater()
        if self.split_load_thread is thread:
            self.split_load_thread = None

    def _export_split_prices(self):
        """Выгружает справочник цен из сплит-формы в Excel."""
        if self.db_mgr is None:
            QMessageBox.warning(self, "Ошибка", "База данных не открыта.")
            return
        df = self._db.get_split_prices()
        if df.empty:
            QMessageBox.warning(self, "Ошибка", "Справочник цен пуст. Сначала загрузите сплит-форму.")
            return

        path, _ = QFileDialog.getSaveFileName(
            self, "Сохранить справочник цен", self.export_folder, "Excel (*.xlsx)"
        )
        if not path:
            return
        if not path.lower().endswith('.xlsx'):
            path += '.xlsx'

        try:
            export_split_prices_to_excel(df, path)
            self._status.showMessage(f"Выгрузка: {path}")
            QMessageBox.information(self, "Выгрузка", f"Справочник сохранён:\n{path}")
        except Exception as e:
            QMessageBox.critical(self, "Ошибка выгрузки", str(e))

    def _clear_split_prices(self):
        """Очищает справочник цен из сплит-формы."""
        if self.db_mgr is None:
            QMessageBox.warning(
                self, "База данных",
                "База данных не открыта.\n\n"
                "Создайте новую базу или откройте существующую на вкладке "
                "«Справочник» (кнопки «Новая база» / «Открыть базу...»).")
            return
            
        reply = QMessageBox.question(
            self, "Подтверждение",
            "Очистить весь справочник цен сплит-формы?",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            QMessageBox.StandardButton.No
        )
        if reply != QMessageBox.StandardButton.Yes:
            return
        self._db.clear_split_prices()
        self._db.save_split_prices_now()
        self._refresh_split_view()
        self._status.showMessage("Справочник цен очищен")

    def _split_record_at(self, view_row: int):
        """Возвращает запись таблицы сплит-формы по номеру строки в представлении.

        Сортировка выполняется внутри модели, поэтому номер строки в QTableView
        совпадает с номером строки модели.

        Args:
            view_row (int): номер строки в представлении (видимая сортировка).

        Returns:
            dict | None: запись или None, если строка вне диапазона.
        """
        return self._split_model.record_at(view_row)

    def _transfer_split_to_materials(self):
        """Переносит выделенные позиции из сплит-формы в справочник материалов.

        Для каждой выделенной строки создаёт или обновляет материал:
        name, unit из сплит-формы; price_2 = price_vat (с НДС 22%),
        price_1 = price_2 * koeff_material (коэффициент для материалов из настроек).
        """
        sel = self._split_table_selection.selectedRows()
        if not sel:
            QMessageBox.warning(self, "Ошибка", "Выделите строки для переноса.")
            return

        items = []
        for row_index in sel:
            rec = self._split_record_at(row_index.row())
            if rec is None:
                continue
            # str(None) дал бы материал с названием "None" — нормализуем.
            name = str(rec['name']).strip() if rec['name'] is not None else ""
            if not name:
                continue
            price_vat = float(rec['price_vat'] or 0.0)
            items.append({
                'name': name,
                'unit': str(rec['unit']).strip() if rec['unit'] is not None else "",
                'price_1': round(price_vat * self.koeff_material, 2),
                'price_2': price_vat,
            })

        if not items:
            QMessageBox.warning(self, "Ошибка", "В выделении нет корректных записей.")
            return

        added, updated = self._db.upsert_materials_bulk(items)
        self._db.flush()
        self._refresh_materials_table()
        self._status.showMessage(f"Перенесено: добавлено {added}, обновлено {updated}")
        QMessageBox.information(self, "Перенос завершён",
                                f"Добавлено материалов: {added}\n"
                                f"Обновлено материалов: {updated}")

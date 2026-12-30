# -*- coding: utf-8 -*-
"""
ui/smeta_tab.py — вкладка «Составление сметы» главного окна.

Собирает панель названия сметы, панель добавления работы, таблицу сметы,
таблицу дополнительных расходов, строку итогов и кнопки управления.
Логика редактирования ячеек вынесена в ui/mixins/smeta_edit_mixin.py.
"""
from PyQt6.QtWidgets import (
    QWidget, QTableWidget, QTableWidgetItem,
    QVBoxLayout, QHBoxLayout, QLabel, QLineEdit,
    QPushButton, QComboBox, QHeaderView, QDoubleSpinBox,
    QAbstractItemView,
)
from PyQt6.QtCore import Qt
from PyQt6.QtGui import QFont

from smeta_core import CALC_HEADERS
from constants import FONT_FAMILY, FONT_SIZE, TABLE_ROW_HEIGHT
from ui.common import _cell, _item, _series_value


class SmetaTabMixin:
    """Сборка вкладки «Составление сметы»."""

    def _create_smeta_tab(self):
        """Собирает вкладку «Составление сметы».

        Создаёт панель названия сметы и разделов, панель добавления работы
        (выпадающий список, объём, показ цен выбранной работы), саму таблицу
        сметы, панель доп. расходов и строку итогов. Результат сохраняется
        в атрибут self.smeta_tab.
        """
        self.smeta_tab = QWidget()
        layout = QVBoxLayout(self.smeta_tab)
        layout.setContentsMargins(4, 4, 4, 4)
        layout.setSpacing(4)

        # Верхняя панель
        top_row = QHBoxLayout()
        self.title_edit = QLineEdit()
        self.title_edit.setText(self.smeta_title)
        self.title_edit.setFixedWidth(750)
        self.title_edit.textChanged.connect(self._on_title_changed)
        top_row.addWidget(QLabel("Название сметы:"))
        top_row.addWidget(self.title_edit)
        top_row.addStretch()

        self.btn_new_smeta = QPushButton("🆕 Новая смета")
        self.btn_new_smeta.clicked.connect(self._new_smeta)
        top_row.addWidget(self.btn_new_smeta)

        self.btn_sections = QPushButton("📑 Разделы")
        self.btn_sections.clicked.connect(self._show_section_dialog)
        self.btn_sections.setFixedWidth(100)

        top_row.addWidget(self.btn_sections)
        layout.addLayout(top_row)

        # Панель добавления работы
        add_row = QHBoxLayout()
        self.work_combo = QComboBox()
        self.work_combo.setFixedWidth(650)
        self.work_combo.setEditable(True)
        self.work_combo.setInsertPolicy(QComboBox.InsertPolicy.NoInsert)
        self.work_combo.currentTextChanged.connect(self._on_work_combo_changed)

        btn_add = QPushButton("➕ Добавить")
        btn_add.clicked.connect(self._add_work_row)
        btn_add.setFixedWidth(110)
        self.btn_add_work = btn_add

        self.vol_spin = QDoubleSpinBox()
        self.vol_spin.setRange(0.001, 999999)
        self.vol_spin.setDecimals(3)
        self.vol_spin.setValue(1.0)
        self.vol_spin.setFixedWidth(100)

        self.price1_label = QLabel("0.00")
        self.price1_label.setFont(QFont(FONT_FAMILY, 10, QFont.Weight.Bold))
        self.price1_label.setFixedWidth(120)
        self.price1_label.setAlignment(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
        self.price1_label.setStyleSheet("color: #555; background: #f5f5f5; padding: 2px 4px; border-radius: 3px;")

        self.price2_label = QLabel("0.00")
        self.price2_label.setFont(QFont(FONT_FAMILY, 10, QFont.Weight.Bold))
        self.price2_label.setFixedWidth(120)
        self.price2_label.setAlignment(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
        self.price2_label.setStyleSheet("color: #555; background: #f5f5f5; padding: 2px 4px; border-radius: 3px;")

        add_row.addWidget(QLabel("Добавить работу:"))
        add_row.addWidget(self.work_combo)
        add_row.addWidget(btn_add)
        add_row.addWidget(QLabel("Объём:"))
        add_row.addWidget(self.vol_spin)
        add_row.addWidget(QLabel("Цена В1:"))
        add_row.addWidget(self.price1_label)
        add_row.addWidget(QLabel("Цена В2:"))
        add_row.addWidget(self.price2_label)
        layout.addLayout(add_row)

        # Плашка блокировки: показывается, когда смета относится к другой базе
        self.smeta_lock_banner = QLabel("⚠ База изменена, редактирование недоступно")
        self.smeta_lock_banner.setStyleSheet(
            "QLabel { background: #FFE1E1; color: #8B0000; border: 1px solid #C0504D;"
            " border-radius: 3px; padding: 4px 8px; font-weight: bold; }")
        self.smeta_lock_banner.setVisible(False)
        layout.addWidget(self.smeta_lock_banner)

        # Таблица сметы
        self.smeta_table = QTableWidget()
        self.smeta_table.setColumnCount(len(CALC_HEADERS))
        self.smeta_table.setHorizontalHeaderLabels(CALC_HEADERS)
        self.smeta_table.setRowCount(0)
        # verticalHeader()/horizontalHeader() в типах PyQt6 возвращают Optional,
        # поэтому заголовки сохраняются в атрибуты экземпляра
        self._smeta_vheader = self._require(self.smeta_table.verticalHeader(),
                                            "Вертикальный заголовок таблицы сметы")
        self._smeta_hheader = self._require(self.smeta_table.horizontalHeader(),
                                            "Горизонтальный заголовок таблицы сметы")
        self._smeta_vheader.setVisible(False)
        self.smeta_table.setAlternatingRowColors(True)
        self.smeta_table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.smeta_table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.smeta_table.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        self._smeta_vheader.setDefaultSectionSize(TABLE_ROW_HEIGHT)
        self._smeta_hheader.setSectionResizeMode(QHeaderView.ResizeMode.Interactive)
        self._smeta_hheader.setStretchLastSection(True)
        self.smeta_table.cellDoubleClicked.connect(self._on_cell_double_click)
        self.smeta_table.customContextMenuRequested.connect(self._show_table_context_menu)
        self._smeta_hheader.sectionResized.connect(self._save_column_widths)
        layout.addWidget(self.smeta_table, 1)  # stretch=1 — растягивается только таблица сметы

        # Итоги
        totals_widget = QWidget()
        totals_layout = QHBoxLayout(totals_widget)
        self.lbl_total1 = QLabel("Итого В1: 0.00 руб.")
        self.lbl_total1.setFont(QFont(FONT_FAMILY, 11, QFont.Weight.Bold))
        self.lbl_total2 = QLabel("Итого В2: 0.00 руб.")
        self.lbl_total2.setFont(QFont(FONT_FAMILY, 11, QFont.Weight.Bold))
        self.lbl_savings = QLabel("Экономия: 0.00 руб. (0.0%)")
        self.lbl_savings.setFont(QFont(FONT_FAMILY, 10))
        totals_layout.addWidget(self.lbl_total1)
        totals_layout.addWidget(self.lbl_total2)
        totals_layout.addWidget(self.lbl_savings)
        totals_layout.addStretch()
        layout.addWidget(totals_widget)

        # Доп. расходы — таблица
        exp_widget = QWidget()
        exp_layout = QVBoxLayout(exp_widget)

        self.extra_table = QTableWidget()
        self.extra_table.setColumnCount(3)
        self.extra_table.setHorizontalHeaderLabels(["Дополнительные затраты", "Стоимость В1", "Стоимость В2"])
        self.extra_table.setRowCount(4)
        self.extra_table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self._extra_vheader = self._require(self.extra_table.verticalHeader(),
                                            "Вертикальный заголовок доп. расходов")
        self._extra_hheader = self._require(self.extra_table.horizontalHeader(),
                                            "Горизонтальный заголовок доп. расходов")
        self._extra_vheader.setVisible(False)
        self._extra_vheader.setDefaultSectionSize(TABLE_ROW_HEIGHT)
        self._extra_hheader.setSectionResizeMode(QHeaderView.ResizeMode.Interactive)
        self._extra_hheader.setStretchLastSection(True)
        self._extra_hheader.sectionResized.connect(self._save_column_widths)
        self.extra_table.cellDoubleClicked.connect(self._on_extra_cell_double_click)

        row_labels = [
            "Накладные и транспортные расходы",
            "Подъёмные механизмы",
            "Вывоз мусора",
            "Бетононасос",
        ]
        for r, label in enumerate(row_labels):
            self.extra_table.setItem(r, 0, QTableWidgetItem(label))
            _item(self.extra_table, r, 0).setTextAlignment(Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter)
            _item(self.extra_table, r, 0).setFlags(_item(self.extra_table, r, 0).flags() & ~Qt.ItemFlag.ItemIsEditable)
            self.extra_table.setItem(r, 1, _cell("0.00", True))
            self.extra_table.setItem(r, 2, _cell("0.00", True))

        # Сигнал подключаем ПОСЛЕ заполнения строк: иначе каждый программный
        # setItem при инициализации вызывает _on_extra_table_changed → лишние
        # push_undo + пересборка сметы (8 шт.) на каждый запуск приложения.
        self.extra_table.cellChanged.connect(self._on_extra_table_changed)
        # Фиксированная высота: 4 строки + шапка
        self.extra_table.setFixedHeight(4 * TABLE_ROW_HEIGHT + 32)
        exp_layout.addWidget(self.extra_table)
        layout.addWidget(exp_widget)

        # Кнопки
        btn_row = QHBoxLayout()
        btn_save = QPushButton("💾 Сохранить"); btn_save.clicked.connect(self._save_draft_now)
        btn_export = QPushButton("📤 Экспорт Excel"); btn_export.clicked.connect(self._export_to_excel)
        btn_import = QPushButton("📥 Импорт Excel"); btn_import.clicked.connect(self._import_from_excel)
        btn_recalc = QPushButton("🔄 Пересчитать"); btn_recalc.clicked.connect(self._recalc_smeta)
        self.btn_recalc = btn_recalc
        btn_clear = QPushButton("🗑 Очистить смету"); btn_clear.clicked.connect(self._clear_smeta)
        btn_settings = QPushButton("⚙️ Настройки")
        btn_settings.clicked.connect(self.show_settings)

        btn_row.addWidget(btn_save)
        btn_row.addWidget(btn_export)
        btn_row.addWidget(btn_import)
        btn_row.addWidget(btn_recalc)
        btn_row.addStretch()
        btn_row.addWidget(btn_settings)
        btn_row.addWidget(btn_clear)
        layout.addLayout(btn_row)

        # Сигналы — для extra_table уже подключён cellChanged

    def _refresh_works_combo(self):
        """Обновляет список работ в выпадающем списке вкладки «Смета».

        Текущий выбор сохраняется, если такая работа ещё есть в справочнике;
        иначе выбирается первая работа. Список справочника запоминается
        в self.works_combo_list.

        Метки цен обновляются явно: сигналы комбобокса на время заполнения
        заблокированы, поэтому программный выбор не вызывает
        _on_work_combo_changed и метки показывали бы цены прежней работы.
        """
        if self.db_mgr is None:
            self.work_combo.blockSignals(True)
            self.work_combo.clear()
            self.work_combo.blockSignals(False)
            self.works_combo_list = []
            self.price1_label.setText("—")
            self.price2_label.setText("—")
            return
        df = self._db.get_works()
        names = df['name'].tolist() if not df.empty else []
        self.works_combo_list = list(names)
        cur = self.work_combo.currentText()
        self.work_combo.blockSignals(True)
        self.work_combo.clear()
        self.work_combo.addItems(names)
        if cur and cur in names:
            self.work_combo.setCurrentText(cur)
        elif names:
            self.work_combo.setCurrentIndex(0)
        self.work_combo.blockSignals(False)
        self._on_work_combo_changed(self.work_combo.currentText())

    def _on_work_combo_changed(self, text):
        """Показывает цены выбранной работы на панели добавления.

        Args:
            text (str): Название работы из выпадающего списка. Для пустого
                текста и неизвестных работ цены сбрасываются в «—», чтобы
                не показывать цены прежней работы.
        """
        if not text:
            self.price1_label.setText("—")
            self.price2_label.setText("—")
            return
        if self.db_mgr is None:
            self.price1_label.setText("—")
            self.price2_label.setText("—")
            return
        work = self._db.get_work_by_name(text)
        if work is not None:
            self.price1_label.setText(f"{float(_series_value(work, 'price_1')):.2f}")
            self.price2_label.setText(f"{float(_series_value(work, 'price_2')):.2f}")
        else:
            # Работа не найдена в справочнике — сбрасываем метки, иначе
            # остаются цены предыдущей выбранной работы.
            self.price1_label.setText("—")
            self.price2_label.setText("—")

    def _on_title_changed(self, text):
        """Обновляет название сметы из поля заголовка (пустое — «Смета»)."""
        self.smeta_title = text.strip() if text else "Смета"
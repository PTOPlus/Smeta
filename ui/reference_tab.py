# -*- coding: utf-8 -*-
"""
ui/reference_tab.py — вкладка «Справочник» главного окна.

Собирает панель выбора базы данных и вложенные вкладки «Работы»,
«Материалы», «Связи». CRUD-логика работ/материалов/связей вынесена
в ui/mixins/ref_crud_mixin.py, сплит-форма — в ui/split_tab.py.
"""
from PyQt6.QtWidgets import (
    QWidget, QTabWidget, QTableWidget,
    QVBoxLayout, QHBoxLayout, QLabel, QLineEdit,
    QPushButton, QComboBox, QFormLayout, QHeaderView,
    QAbstractItemView, QDoubleSpinBox, QSplitter,
)
from PyQt6.QtCore import Qt

from constants import TABLE_ROW_HEIGHT


class ReferenceTabMixin:
    """Сборка вкладок «Справочник» (панель БД + Работы/Материалы/Связи)."""

    # =======================================================================
    # Вкладка «Справочник»
    # =======================================================================
    def _create_reference_tab(self):
        """Собирает вкладку «Справочник».

        Создаёт панель выбора базы данных (список .db-файлов, создание,
        открытие, обновление) и вложенные вкладки «Работы», «Материалы»,
        «Связи». Результат сохраняется в атрибут self.ref_tab.
        """
        self.ref_tab = QWidget()
        layout = QVBoxLayout(self.ref_tab)
        layout.setContentsMargins(4, 4, 4, 4)
        layout.setSpacing(4)

        # --- Панель выбора базы данных ---
        db_row = QHBoxLayout()
        db_row.addWidget(QLabel("📁 База данных:"))

        self.db_combo = QComboBox()
        self.db_combo.setFixedWidth(300)
        self.db_combo.currentTextChanged.connect(self._on_db_selected)
        db_row.addWidget(self.db_combo)

        self.btn_new_db = QPushButton("➕ Новая база")
        self.btn_new_db.clicked.connect(self._show_new_database_dialog)
        db_row.addWidget(self.btn_new_db)

        self.btn_open_db = QPushButton("📂 Открыть базу...")
        self.btn_open_db.clicked.connect(self._open_existing_db)
        db_row.addWidget(self.btn_open_db)

        self.btn_refresh_dbs = QPushButton("🔄 Обновить")
        self.btn_refresh_dbs.clicked.connect(self._refresh_db_list)
        db_row.addWidget(self.btn_refresh_dbs)

        db_row.addStretch()
        layout.addLayout(db_row)

        self.ref_tabs = QTabWidget()
        layout.addWidget(self.ref_tabs)

        self._create_works_table_tab()
        self.ref_tabs.addTab(self.works_tab, "Работы")

        self._create_materials_table_tab()
        self.ref_tabs.addTab(self.materials_tab, "Материалы")

        self._create_links_tab()
        self.ref_tabs.addTab(self.links_tab, "Связи")

        self._create_split_prices_tab()
        self.ref_tabs.addTab(self.split_tab, "Сплит-форма (цены)")

        self._refresh_db_list()

    def _create_ref_table_tab(self, kind):
        """Создаёт вкладку справочника для работ или материалов.

        Args:
            kind (str): «work» — вкладка «Работы», «material» — «Материалы».

        Returns:
            QWidget: созданная вкладка.
        """
        spec = {
            "work": {
                "tab": "works_tab",
                "filter": "works_filter_edit",
                "table": "works_table",
                "vheader": "_works_vheader",
                "hheader": "_works_hheader",
                "fields": ("ref_work_name", "ref_work_unit",
                           "ref_work_price1", "ref_work_price2"),
                "buttons": ("btn_add_work", "btn_update_work", "btn_delete_work"),
                "filter_slot": self._filter_works,
                "double_click_slot": self._on_works_double_click,
                "item_changed_slot": self._on_work_item_changed,
                "refresh": self._refresh_works_table,
                "header_title": "таблицы работ",
            },
            "material": {
                "tab": "materials_tab",
                "filter": "materials_filter_edit",
                "table": "materials_table",
                "vheader": "_materials_vheader",
                "hheader": "_materials_hheader",
                "fields": ("ref_mat_name", "ref_mat_unit",
                           "ref_mat_price1", "ref_mat_price2"),
                "buttons": ("btn_add_mat", "btn_update_mat", "btn_delete_mat"),
                "filter_slot": self._filter_materials,
                "double_click_slot": self._on_materials_double_click,
                "item_changed_slot": self._on_material_item_changed,
                "refresh": self._refresh_materials_table,
                "header_title": "таблицы материалов",
            },
        }[kind]

        tab = QWidget()
        layout = QVBoxLayout(tab)
        layout.setContentsMargins(4, 4, 4, 4)
        layout.setSpacing(4)

        filter_row = QHBoxLayout()
        filter_edit = QLineEdit()
        filter_edit.setPlaceholderText("Поиск...")
        filter_edit.setFixedWidth(300)
        filter_edit.textChanged.connect(spec["filter_slot"])
        filter_row.addWidget(QLabel("Поиск:"))
        filter_row.addWidget(filter_edit)
        filter_row.addStretch()
        layout.addLayout(filter_row)

        table = QTableWidget()
        table.setColumnCount(5)
        table.setHorizontalHeaderLabels(["№", "Название", "Ед. изм.", "Цена В1", "Цена В2"])
        table.setEditTriggers(QAbstractItemView.EditTrigger.DoubleClicked)
        table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        vheader = self._require(table.verticalHeader(),
                                f"Вертикальный заголовок {spec['header_title']}")
        hheader = self._require(table.horizontalHeader(),
                                f"Горизонтальный заголовок {spec['header_title']}")
        vheader.setVisible(False)
        vheader.setDefaultSectionSize(TABLE_ROW_HEIGHT)
        hheader.setSectionResizeMode(QHeaderView.ResizeMode.Interactive)
        hheader.setStretchLastSection(True)
        hheader.sectionResized.connect(self._save_column_widths)
        table.cellDoubleClicked.connect(spec["double_click_slot"])
        table.itemChanged.connect(spec["item_changed_slot"])
        layout.addWidget(table)

        form = QFormLayout()
        name_edit = QLineEdit()
        unit_edit = QLineEdit()
        price1_spin = QDoubleSpinBox(); price1_spin.setRange(0, 99999999); price1_spin.setDecimals(2)
        price2_spin = QDoubleSpinBox(); price2_spin.setRange(0, 99999999); price2_spin.setDecimals(2)
        form.addRow("Название:", name_edit)
        form.addRow("Ед. изм.:", unit_edit)
        form.addRow("Цена В1:", price1_spin)
        form.addRow("Цена В2:", price2_spin)
        layout.addLayout(form)

        btn_row = QHBoxLayout()
        btn_add = QPushButton("➕ Добавить")
        btn_add.clicked.connect(lambda: self._add_ref(kind))
        btn_update = QPushButton("✏️ Обновить")
        btn_update.clicked.connect(lambda: self._update_ref(kind))
        btn_delete = QPushButton("🗑 Удалить")
        btn_delete.clicked.connect(lambda: self._delete_ref(kind))
        btn_row.addWidget(btn_add)
        btn_row.addWidget(btn_update)
        btn_row.addWidget(btn_delete)
        btn_row.addStretch()
        layout.addLayout(btn_row)

        setattr(self, spec["tab"], tab)
        setattr(self, spec["filter"], filter_edit)
        setattr(self, spec["table"], table)
        setattr(self, spec["vheader"], vheader)
        setattr(self, spec["hheader"], hheader)
        name_attr, unit_attr, price1_attr, price2_attr = spec["fields"]
        setattr(self, name_attr, name_edit)
        setattr(self, unit_attr, unit_edit)
        setattr(self, price1_attr, price1_spin)
        setattr(self, price2_attr, price2_spin)
        add_attr, update_attr, delete_attr = spec["buttons"]
        setattr(self, add_attr, btn_add)
        setattr(self, update_attr, btn_update)
        setattr(self, delete_attr, btn_delete)

        spec["refresh"]()
        return tab

    def _create_works_table_tab(self):
        """Собирает вкладку «Работы» справочника."""
        self._create_ref_table_tab("work")

    def _create_materials_table_tab(self):
        """Собирает вкладку «Материалы» справочника."""
        self._create_ref_table_tab("material")

    def _create_links_tab(self):
        """Собирает вкладку «Связи» справочника.

        Окно разделено на две панели: слева — список всех работ с поиском,
        справа — таблица закреплённых за выбранной работой материалов
        (материал, единица измерения, нормы расхода и цены вариантов В1/В2,
        признак округления) и кнопки добавления/удаления связи. Список работ
        заполняется _refresh_link_works_combo().
        """
        self.links_tab = QWidget()
        layout = QVBoxLayout(self.links_tab)
        layout.setContentsMargins(4, 4, 4, 4)
        layout.setSpacing(4)

        self._link_works = []
        splitter = QSplitter(Qt.Orientation.Horizontal)
        self.links_splitter = splitter

        # --- Левая панель: список работ ---
        left_panel = QWidget()
        left_layout = QVBoxLayout(left_panel)
        left_layout.setContentsMargins(0, 0, 0, 0)
        left_layout.setSpacing(4)

        filter_row = QHBoxLayout()
        filter_row.addWidget(QLabel("Поиск:"))
        self.link_work_filter = QLineEdit()
        self.link_work_filter.setPlaceholderText("Поиск работ...")
        self.link_work_filter.textChanged.connect(self._filter_link_works)
        filter_row.addWidget(self.link_work_filter)
        left_layout.addLayout(filter_row)

        self.links_works_table = QTableWidget()
        self.links_works_table.setColumnCount(2)
        self.links_works_table.setHorizontalHeaderLabels(["Работа", "Ед. изм."])
        self.links_works_table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.links_works_table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.links_works_table.setSelectionMode(QAbstractItemView.SelectionMode.SingleSelection)
        self._links_works_vheader = self._require(self.links_works_table.verticalHeader(),
                                                  "Вертикальный заголовок списка работ связей")
        self._links_works_hheader = self._require(self.links_works_table.horizontalHeader(),
                                                  "Горизонтальный заголовок списка работ связей")
        self._links_works_vheader.setVisible(False)
        self._links_works_vheader.setDefaultSectionSize(TABLE_ROW_HEIGHT)
        self._links_works_hheader.setSectionResizeMode(QHeaderView.ResizeMode.Interactive)
        self._links_works_hheader.setStretchLastSection(True)
        self.links_works_table.itemSelectionChanged.connect(self._on_link_work_selected)
        self._links_works_hheader.sectionResized.connect(self._save_column_widths)
        left_layout.addWidget(self.links_works_table)
        splitter.addWidget(left_panel)

        # --- Правая панель: материалы выбранной работы ---
        right_panel = QWidget()
        right_layout = QVBoxLayout(right_panel)
        right_layout.setContentsMargins(0, 0, 0, 0)
        right_layout.setSpacing(4)

        header_row = QHBoxLayout()
        header_row.addWidget(QLabel("Работа:"))
        self.link_work_name_label = QLabel("—")
        self.link_work_name_label.setMinimumWidth(200)
        self.link_work_name_label.setStyleSheet(
            "color: #333; background: #f5f5f5; padding: 2px 6px; border-radius: 3px;"
        )
        header_row.addWidget(self.link_work_name_label, 1)

        # Нередактируемое поле с единицей измерения выбранной работы
        self.link_work_unit_label = QLabel("—")
        self.link_work_unit_label.setMinimumWidth(90)
        self.link_work_unit_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.link_work_unit_label.setStyleSheet(
            "color: #555; background: #f5f5f5; padding: 2px 6px; border-radius: 3px;"
        )
        header_row.addWidget(QLabel("Ед. изм.:"))
        header_row.addWidget(self.link_work_unit_label)
        right_layout.addLayout(header_row)

        self.links_table = QTableWidget()
        self.links_table.setColumnCount(7)
        self.links_table.setHorizontalHeaderLabels(["Материал", "Ед. изм.", "Расход В1", "Расход В2", "Цена В1", "Цена В2", "Окр. ↑"])
        self.links_table.setEditTriggers(QAbstractItemView.EditTrigger.DoubleClicked)
        self.links_table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self._links_vheader = self._require(self.links_table.verticalHeader(),
                                            "Вертикальный заголовок таблицы связей")
        self._links_hheader = self._require(self.links_table.horizontalHeader(),
                                            "Горизонтальный заголовок таблицы связей")
        self._links_vheader.setVisible(False)
        self._links_vheader.setDefaultSectionSize(TABLE_ROW_HEIGHT)
        self._links_hheader.setSectionResizeMode(QHeaderView.ResizeMode.Interactive)
        self._links_hheader.setStretchLastSection(True)
        self._links_hheader.sectionResized.connect(self._save_column_widths)
        self.links_table.itemChanged.connect(self._on_link_item_changed)
        right_layout.addWidget(self.links_table)

        btn_row = QHBoxLayout()
        self.btn_add_link = QPushButton("➕ Добавить связь"); self.btn_add_link.clicked.connect(self._add_link)
        self.btn_remove_link = QPushButton("🗑 Удалить связь"); self.btn_remove_link.clicked.connect(self._remove_link)
        btn_row.addWidget(self.btn_add_link)
        btn_row.addWidget(self.btn_remove_link)
        btn_row.addStretch()
        right_layout.addLayout(btn_row)
        splitter.addWidget(right_panel)

        splitter.setStretchFactor(0, 1)
        splitter.setStretchFactor(1, 3)
        splitter.setSizes([300, 900])
        splitter.splitterMoved.connect(self._save_column_widths)
        layout.addWidget(splitter)

        self._refresh_link_works_combo()
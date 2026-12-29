# -*- coding: utf-8 -*-
"""
dialogs.py
Диалоги приложения «Сметчик PRO»: создание новой базы данных, настройки
приложения и управление разделами сметы.
"""
import os

from PyQt6.QtWidgets import (
    QDialog, QVBoxLayout, QHBoxLayout, QLabel, QLineEdit, QPushButton,
    QComboBox, QMessageBox, QFileDialog, QFormLayout, QHeaderView,
    QDoubleSpinBox, QAbstractItemView, QTableWidget, QTableWidgetItem,
    QGroupBox, QCheckBox, QSpinBox, QRadioButton,
)

from constants import (
    AUTOSAVE_MODES, AUTOSAVE_EVENTS, AUTOSAVE_MODE_EVENTS,
    AUTOSAVE_MODE_INTERVAL, AUTOSAVE_INTERVAL_DEFAULT_MIN,
    AUTOSAVE_INTERVAL_MIN, AUTOSAVE_INTERVAL_MAX,
    UNDO_LIMIT_DEFAULT, UNDO_LIMIT_MIN, UNDO_LIMIT_MAX,
    KOEFF_MIN, KOEFF_MAX,
)


class DatabaseStartupDialog(QDialog):
    """Диалог выбора базы данных при запуске, если настройки отсутствуют или путь недоступен."""

    def __init__(self, parent=None):
        """Строит диалог с двумя вариантами: создать новую базу или открыть существующую.

        Args:
            parent: Родительский виджет или None.
        """
        super().__init__(parent)
        self.setWindowTitle("Настройка базы данных")
        self.setFixedSize(480, 260)

        layout = QVBoxLayout()
        layout.setSpacing(16)

        title = QLabel("База данных не найдена или путь к ней недоступен.")
        title.setStyleSheet("font-size: 11pt; font-weight: bold;")
        title.setWordWrap(True)
        layout.addWidget(title)

        desc = QLabel(
            "Выберите действие:\n\n"
            "• Создать новую базу данных в выбранном каталоге\n"
            "• Открыть файл существующей базы данных (.db)"
        )
        desc.setStyleSheet("color: #555;")
        desc.setWordWrap(True)
        layout.addWidget(desc)

        layout.addStretch()

        btn_row = QHBoxLayout()

        self.btn_create = QPushButton("➕ Создать новую базу")
        self.btn_create.setMinimumHeight(36)
        self.btn_create.clicked.connect(self._on_create)

        self.btn_open = QPushButton("📂 Открыть существующую")
        self.btn_open.setMinimumHeight(36)
        self.btn_open.clicked.connect(self._on_open)

        btn_row.addWidget(self.btn_create)
        btn_row.addWidget(self.btn_open)
        layout.addLayout(btn_row)

        self.setLayout(layout)

        self._action = None
        self._folder = None
        self._name = None

    def _on_create(self):
        """Выбирает папку для создания новой базы данных."""
        folder = QFileDialog.getExistingDirectory(self, "Выберите папку для новой базы данных")
        if folder:
            self._action = "create"
            self._folder = folder
            self._name = "smeta_db"
            self.accept()

    def _on_open(self):
        """Выбирает существующий файл базы данных."""
        path, _ = QFileDialog.getOpenFileName(
            self, "Выберите файл базы данных", "", "База данных (*.db);;Все файлы (*)"
        )
        if path:
            self._action = "open"
            self._folder, filename = os.path.split(path)
            self._name = os.path.splitext(filename)[0]
            self.accept()

    def get_result(self):
        """Возвращает результат выбора пользователя.

        Returns:
            tuple[str|None, str|None, str|None]: (действие, папка, имя базы)
            или (None, None, None) при отмене.
        """
        return (self._action, self._folder, self._name)


class NewDatabaseDialog(QDialog):
    """Диалог создания новой базы данных или выбора существующей."""

    def __init__(self, parent=None):
        """Строит диалог с полями папки и имени новой базы данных.

        Args:
            parent: Родительское виджет (окно приложения) или None.
        """
        super().__init__(parent)
        self.setWindowTitle("Новая база данных")
        self.setFixedSize(500, 300)

        layout = QVBoxLayout()

        # Выбор папки
        form = QFormLayout()
        self.folder_edit = QLineEdit()
        self.folder_edit.setText(os.path.join(os.getcwd(), "db"))
        self.folder_edit.setPlaceholderText("Папка для базы данных")

        self.name_edit = QLineEdit()
        self.name_edit.setText("smeta_db")
        self.name_edit.setPlaceholderText("Имя базы (без расширения)")

        btn_browse = QPushButton("...")
        btn_browse.clicked.connect(self._browse_folder)

        folder_row = QHBoxLayout()
        folder_row.addWidget(self.folder_edit)
        folder_row.addWidget(btn_browse)

        form.addRow("Папка базы данных:", folder_row)
        form.addRow("Имя базы данных:", self.name_edit)
        layout.addLayout(form)

        # Описание
        desc = QLabel(
            "Создаёт новую пустую базу данных SQLite в указанной папке.\n"
            "Существующие файлы базы в этой папке не изменяются."
        )
        desc.setWordWrap(True)
        desc.setStyleSheet("color: #666; font-size: 10pt;")
        layout.addWidget(desc)

        # Кнопки
        btn_row = QHBoxLayout()
        btn_create = QPushButton("Создать базу")
        btn_create.setDefault(True)
        btn_cancel = QPushButton("Отмена")

        btn_create.clicked.connect(self.accept)
        btn_cancel.clicked.connect(self.reject)

        btn_row.addStretch()
        btn_row.addWidget(btn_create)
        btn_row.addWidget(btn_cancel)
        layout.addLayout(btn_row)

        self.setLayout(layout)

    def _browse_folder(self):
        """Открывает диалог выбора папки и подставляет путь в поле папки."""
        d = QFileDialog.getExistingDirectory(self, "Выберите папку")
        if d:
            self.folder_edit.setText(d)

    def get_values(self):
        """Возвращает параметры новой базы, введённые пользователем.

        Returns:
            tuple[str, str]: (путь к папке базы, имя базы без расширения).
        """
        return (
            self.folder_edit.text().strip(),
            self.name_edit.text().strip(),
        )


class SettingsDialog(QDialog):
    """Диалог настроек приложения.

    Содержит: папки базы данных и экспорта, коэффициенты автоподстановки цены
    В1 от В2 (отдельно для работ и материалов), лимит истории действий
    (Undo/Redo) и настройки автосохранения черновика: по времени (каждые
    N минут) или по перечню условий.
    """

    def __init__(self, parent=None):
        """Строит диалог настроек.

        Args:
            parent: Родительское виджет (окно приложения) или None.
        """
        super().__init__(parent)
        self.setWindowTitle("Настройки")
        self.setMinimumSize(560, 700)

        folder_w = QLineEdit()
        export_w = QLineEdit()
        koeff_work_w = QDoubleSpinBox()
        koeff_work_w.setRange(KOEFF_MIN, KOEFF_MAX)
        koeff_work_w.setDecimals(3)
        koeff_work_w.setValue(1.0)
        koeff_mat_w = QDoubleSpinBox()
        koeff_mat_w.setRange(KOEFF_MIN, KOEFF_MAX)
        koeff_mat_w.setDecimals(3)
        koeff_mat_w.setValue(1.0)

        btn_browse_folder = QPushButton("...")
        btn_browse_export = QPushButton("...")

        def on_browse_folder():
            """Выбирает папку базы данных через диалог и подставляет её в поле."""
            d = QFileDialog.getExistingDirectory(self, "Папка базы данных")
            if d:
                folder_w.setText(d)

        def on_browse_export():
            """Выбирает папку экспорта смет через диалог и подставляет её в поле."""
            d = QFileDialog.getExistingDirectory(self, "Папка экспорта смет")
            if d:
                export_w.setText(d)

        btn_browse_folder.clicked.connect(on_browse_folder)
        btn_browse_export.clicked.connect(on_browse_export)

        row_folder = QHBoxLayout()
        row_folder.addWidget(QLabel("Папка базы данных:"))
        row_folder.addWidget(folder_w)
        row_folder.addWidget(btn_browse_folder)

        row_export = QHBoxLayout()
        row_export.addWidget(QLabel("Папка экспорта:"))
        row_export.addWidget(export_w)
        row_export.addWidget(btn_browse_export)

        row_koeff_work = QHBoxLayout()
        row_koeff_work.addWidget(QLabel("Коэффициент В1 от В2 (работы):"))
        row_koeff_work.addWidget(koeff_work_w)

        row_koeff_mat = QHBoxLayout()
        row_koeff_mat.addWidget(QLabel("Коэффициент В1 от В2 (материалы):"))
        row_koeff_mat.addWidget(koeff_mat_w)

        # --- История действий (Undo/Redo) ---
        undo_group = QGroupBox("История действий (Undo/Redo)")
        undo_layout = QHBoxLayout()
        undo_layout.addWidget(QLabel("Запоминаемых действий:"))
        undo_limit_spin = QSpinBox()
        undo_limit_spin.setRange(UNDO_LIMIT_MIN, UNDO_LIMIT_MAX)
        undo_limit_spin.setValue(UNDO_LIMIT_DEFAULT)
        undo_limit_spin.setToolTip(
            "Сколько последних действий хранит undo-стек "
            "(сколько раз можно отменить через Ctrl+Z)."
        )
        undo_layout.addWidget(undo_limit_spin)
        undo_layout.addStretch()
        undo_group.setLayout(undo_layout)

        # --- Автосохранение черновика ---
        autosave_group = QGroupBox("Автосохранение черновика")
        autosave_layout = QVBoxLayout()

        mode_row = QHBoxLayout()
        mode_row.addWidget(QLabel("Режим:"))
        autosave_mode_combo = QComboBox()
        for key, label in AUTOSAVE_MODES:
            autosave_mode_combo.addItem(label, key)
        autosave_mode_combo.setCurrentIndex(0)
        mode_row.addWidget(autosave_mode_combo)
        mode_row.addStretch()
        autosave_layout.addLayout(mode_row)

        interval_row = QHBoxLayout()
        interval_row.addWidget(QLabel("Сохранять каждые:"))
        autosave_interval_spin = QSpinBox()
        autosave_interval_spin.setRange(AUTOSAVE_INTERVAL_MIN, AUTOSAVE_INTERVAL_MAX)
        autosave_interval_spin.setValue(AUTOSAVE_INTERVAL_DEFAULT_MIN)
        autosave_interval_spin.setSuffix(" мин")
        interval_row.addWidget(autosave_interval_spin)
        interval_row.addStretch()
        autosave_layout.addLayout(interval_row)

        events_title = QLabel("Сохранять при событиях:")
        autosave_layout.addWidget(events_title)

        event_checks = {}
        for key, label in AUTOSAVE_EVENTS:
            cb = QCheckBox(label)
            cb.setChecked(True)
            event_checks[key] = cb
            autosave_layout.addWidget(cb)

        autosave_group.setLayout(autosave_layout)

        def update_autosave_enabled():
            """Включает только элементы выбранного режима автосохранения."""
            mode = autosave_mode_combo.currentData()
            is_interval = mode == AUTOSAVE_MODE_INTERVAL
            autosave_interval_spin.setEnabled(is_interval)
            events_title.setEnabled(not is_interval)
            for cb in event_checks.values():
                cb.setEnabled(not is_interval)

        autosave_mode_combo.currentIndexChanged.connect(update_autosave_enabled)
        update_autosave_enabled()

        btn_save = QPushButton("Сохранить")
        btn_cancel = QPushButton("Отмена")
        btn_save.setDefault(True)
        btn_save.clicked.connect(self.accept)
        btn_cancel.clicked.connect(self.reject)

        row_btn = QHBoxLayout()
        row_btn.addWidget(btn_save)
        row_btn.addWidget(btn_cancel)

        layout = QVBoxLayout()
        layout.addLayout(row_folder)
        layout.addLayout(row_export)
        layout.addLayout(row_koeff_work)
        layout.addLayout(row_koeff_mat)
        layout.addWidget(undo_group)
        layout.addWidget(autosave_group)
        layout.addStretch()
        layout.addLayout(row_btn)
        self.setLayout(layout)

        self.folder_edit = folder_w
        self.export_edit = export_w
        self.koeff_work_spin = koeff_work_w
        self.koeff_mat_spin = koeff_mat_w
        self.undo_limit_spin = undo_limit_spin
        self.autosave_mode_combo = autosave_mode_combo
        self.autosave_interval_spin = autosave_interval_spin
        self.autosave_event_checks = event_checks
        self._update_autosave_enabled = update_autosave_enabled

    def set_values(self, values):
        """Заполняет элементы диалога текущими настройками приложения.

        Args:
            values (dict): словарь настроек с ключами 'folder', 'export',
                'koeff_work', 'koeff_material', 'undo_limit', 'autosave_mode',
                'autosave_interval_min', 'autosave_events'.
        """
        self.folder_edit.setText(values.get('folder', ''))
        self.export_edit.setText(values.get('export', ''))
        self.koeff_work_spin.setValue(values.get('koeff_work', 1.0))
        self.koeff_mat_spin.setValue(values.get('koeff_material', 1.0))
        self.undo_limit_spin.setValue(values.get('undo_limit', UNDO_LIMIT_DEFAULT))
        self.autosave_interval_spin.setValue(
            values.get('autosave_interval_min', AUTOSAVE_INTERVAL_DEFAULT_MIN))

        mode = values.get('autosave_mode', AUTOSAVE_MODE_EVENTS)
        idx = self.autosave_mode_combo.findData(mode)
        self.autosave_mode_combo.setCurrentIndex(idx if idx >= 0 else 0)

        events = values.get('autosave_events', {})
        for key, cb in self.autosave_event_checks.items():
            cb.setChecked(bool(events.get(key, True)))
        self._update_autosave_enabled()

    def get_values(self):
        """Возвращает настройки, выбранные пользователем.

        Returns:
            dict: {'folder', 'export', 'koeff_work', 'koeff_material',
            'undo_limit', 'autosave_mode', 'autosave_interval_min',
            'autosave_events'} — папки базы и экспорта, коэффициенты цены В1
            от В2 для работ и материалов, лимит undo-стека, режим и интервал
            автосохранения, включённые события автосохранения.
        """
        return {
            'folder': self.folder_edit.text().strip(),
            'export': self.export_edit.text().strip(),
            'koeff_work': self.koeff_work_spin.value(),
            'koeff_material': self.koeff_mat_spin.value(),
            'undo_limit': self.undo_limit_spin.value(),
            'autosave_mode': self.autosave_mode_combo.currentData(),
            'autosave_interval_min': self.autosave_interval_spin.value(),
            'autosave_events': {
                key: cb.isChecked()
                for key, cb in self.autosave_event_checks.items()
            },
        }


class SectionDialog(QDialog):
    """Диалог для управления разделами сметы."""

    def __init__(self, sections, parent=None, anchor_row=None, anchor_text=None):
        """Строит диалог со списком разделов и полем добавления нового.

        Args:
            sections (list[str]): Текущий список названий разделов сметы.
                Копируется, исходный список диалогом не изменяется.
            parent: Родительский виджет (окно приложения) или None.
            anchor_row (int | None): Номер строки сметы, относительно
                которой будет вставлен новый раздел. ``None`` — строка
                не выбрана, новый раздел добавляется в начало сметы.
            anchor_text (str): Название строки- якоря (для подсказки
                в диалоге).
        """
        super().__init__(parent)
        self.setWindowTitle("Разделы сметы")
        self.setMinimumSize(400, 300)
        self.sections = list(sections)
        self._initial_sections = list(sections)
        self._anchor_row = anchor_row
        self._anchor_text = anchor_text or ""

        layout = QVBoxLayout()

        form = QFormLayout()
        self.name_edit = QLineEdit()
        self.name_edit.setPlaceholderText("Название нового раздела")
        form.addRow("Название:", self.name_edit)

        btn_add = QPushButton("Добавить раздел")
        btn_add.clicked.connect(self._add_section)
        form.addRow("", btn_add)
        layout.addLayout(form)

        # Положение нового раздела относительно выбранной строки сметы
        pos_group = QGroupBox("Положение нового раздела")
        pos_layout = QVBoxLayout()
        if self._anchor_row is not None:
            hint = f"Выбранная строка {self._anchor_row + 1}"
            if self._anchor_text:
                hint += f": {self._anchor_text[:60]}"
            pos_layout.addWidget(QLabel(hint))
            self.radio_above = QRadioButton("Выше выбранной строки")
            self.radio_below = QRadioButton("Ниже выбранной строки")
            self.radio_above.setChecked(True)
            pos_layout.addWidget(self.radio_above)
            pos_layout.addWidget(self.radio_below)
        else:
            self.radio_above = None
            self.radio_below = None
            hint = QLabel("Строка в смете не выбрана — новый раздел будет добавлен в начало сметы.")
            hint.setWordWrap(True)
            pos_layout.addWidget(hint)
        pos_group.setLayout(pos_layout)
        layout.addWidget(pos_group)

        self.list_widget = QTableWidget()
        self.list_widget.setColumnCount(2)
        self.list_widget.setHorizontalHeaderLabels(["№", "Название"])
        self.list_widget.horizontalHeader().setSectionResizeMode(1, QHeaderView.ResizeMode.Stretch)
        self.list_widget.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.list_widget.setSelectionMode(QAbstractItemView.SelectionMode.SingleSelection)
        self._refresh_list()
        layout.addWidget(self.list_widget)

        btn_remove = QPushButton("Удалить выбранный")
        btn_remove.clicked.connect(self._remove_selected)
        btn_ok = QPushButton("OK")
        btn_cancel = QPushButton("Отмена")
        btn_ok.setDefault(True)

        row_btn = QHBoxLayout()
        row_btn.addWidget(btn_remove)
        row_btn.addStretch()
        row_btn.addWidget(btn_cancel)
        row_btn.addWidget(btn_ok)
        layout.addLayout(row_btn)

        btn_ok.clicked.connect(self.accept)
        btn_cancel.clicked.connect(self.reject)
        self.setLayout(layout)

    def _refresh_list(self):
        """Перезаполняет таблицу разделов текущим содержимым self.sections."""
        self.list_widget.setRowCount(len(self.sections))
        for i, sec in enumerate(self.sections):
            self.list_widget.setItem(i, 0, QTableWidgetItem(str(i + 1)))
            self.list_widget.setItem(i, 1, QTableWidgetItem(sec))

    def _add_section(self):
        """Добавляет раздел из поля ввода; дубликаты отклоняются с предупреждением.

        Проверка дубликатов регистронезависимая: «Кровля» и «кровля» — один
        раздел (сравнение по casefold, как в db_manager._norm_name).
        """
        name = self.name_edit.text().strip()
        if not name:
            return
        if any(name.casefold() == s.casefold() for s in self.sections):
            QMessageBox.warning(self, "Ошибка", "Раздел уже существует.")
            return
        self.sections.append(name)
        self.name_edit.clear()
        self._refresh_list()

    def _remove_selected(self):
        """Удаляет раздел, выделенный в таблице (если выделение есть)."""
        rows = self.list_widget.selectionModel().selectedRows()
        if not rows:
            return
        self.sections.pop(rows[0].row())
        self._refresh_list()

    def get_sections(self):
        """Возвращает список разделов после работы диалога.

        Returns:
            list[str]: Названия разделов в порядке их следования в смете.
        """
        return self.sections

    def get_added_sections(self):
        """Возвращает разделы, добавленные в этом диалоге.

        Returns:
            list[str]: Названия новых разделов в порядке добавления.
        """
        return [s for s in self.sections if s not in self._initial_sections]

    def get_removed_sections(self):
        """Возвращает разделы, удалённые в этом диалоге.

        Returns:
            list[str]: Названия удалённых разделов в исходном порядке.
        """
        return [s for s in self._initial_sections if s not in self.sections]

    def get_insert_position(self):
        """Возвращает выбранное положение нового раздела.

        Returns:
            str: ``"above"`` — выше выбранной строки, ``"below"`` — ниже.
                Если строка не выбрана, возвращается ``"above"`` (раздел
                добавляется в начало сметы).
        """
        if self.radio_below is not None and self.radio_below.isChecked():
            return "below"
        return "above"

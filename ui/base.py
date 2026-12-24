# -*- coding: utf-8 -*-
"""Базовый миксин главного окна: свойства доступа и сужение типов PyQt6."""
from PyQt6.QtWidgets import QStatusBar, QWidget, QHeaderView
from PyQt6.QtCore import QAbstractItemModel, QItemSelectionModel

from db_manager import DatabaseManager


class BaseMixin:
    """Содержит свойства-обёртки и стабы типов, общие для всех миксинов."""

    # --- Стабы типизации для элементов, объявленных в PyQt6 как Optional ---
    _status: QStatusBar
    _smeta_vheader: QHeaderView
    _smeta_hheader: QHeaderView
    _extra_vheader: QHeaderView
    _extra_hheader: QHeaderView
    _works_vheader: QHeaderView
    _works_hheader: QHeaderView
    _materials_vheader: QHeaderView
    _materials_hheader: QHeaderView
    _links_vheader: QHeaderView
    _links_hheader: QHeaderView
    _split_vheader: QHeaderView
    _split_hheader: QHeaderView

    @property
    def _db(self) -> DatabaseManager:
        """Возвращает менеджер БД, сужая тип до не-None.

        ``self.db_mgr`` объявлен как ``DatabaseManager | None`` (при старте он
        может не открыться). Большинство методов работают только при открытой
        базе, поэтому вместо проверок ``if self.db_mgr is None`` в каждом из
        них используется этот property: он гарантирует анализатору не-None тип
        и бросает понятную ошибку, если соединения всё-таки нет.
        """
        if self.db_mgr is None:
            raise RuntimeError("Нет соединения с базой данных")
        return self.db_mgr

    @property
    def _smeta_viewport(self) -> QWidget:
        """Возвращает вьюпорт таблицы сметы (см. ``_require``)."""
        return self._require(self.smeta_table.viewport(), "Вьюпорт таблицы сметы")

    @property
    def _smeta_table_selection(self) -> QItemSelectionModel:
        """Возвращает модель выделения таблицы сметы (см. ``_require``)."""
        return self._require(self.smeta_table.selectionModel(),
                             "Модель выделения таблицы сметы")

    @property
    def _split_table_selection(self) -> QItemSelectionModel:
        """Возвращает модель выделения таблицы сплит-формы (см. ``_require``)."""
        return self._require(self.split_table.selectionModel(),
                             "Модель выделения сплит-формы")

    @property
    def _extra_viewport(self) -> QWidget:
        """Возвращает вьюпорт таблицы доп. расходов (см. ``_require``)."""
        return self._require(self.extra_table.viewport(), "Вьюпорт таблицы доп. расходов")

    @property
    def _extra_model(self) -> QAbstractItemModel:
        """Возвращает модель таблицы доп. расходов (см. ``_require``)."""
        return self._require(self.extra_table.model(), "Модель таблицы доп. расходов")

    @property
    def _smeta_model(self) -> QAbstractItemModel:
        """Возвращает модель таблицы сметы (см. ``_require``)."""
        return self._require(self.smeta_table.model(), "Модель таблицы сметы")

    @property
    def _split_model_ref(self) -> QAbstractItemModel:
        """Возвращает модель таблицы сплит-формы (см. ``_require``)."""
        return self._require(self.split_table.model(), "Модель таблицы сплит-формы")

    @staticmethod
    def _require(obj, what):
        """Возвращает ``obj``, сужая тип до не-None.

        В типах PyQt6 некоторые геттеры (``statusBar()``, ``menuBar()``,
        ``verticalHeader()``, ``horizontalHeader()``, ``item()``,
        ``selectionModel()``) объявлены как возвращающие ``Optional``.
        В рантайме они всегда возвращают объект, но статическому анализатору
        этого недостаточно. Этот helper выполняет сужение типа в одном месте,
        не загромождая код проверками ``if obj is None``.

        Args:
            obj: Любой объект, возможно ``None``.
            what (str): Название элемента — попадает в сообщение об ошибке.

        Returns:
            Тот же объект, но с типом, исключающим ``None``.

        Raises:
            RuntimeError: Если объект unexpectedly оказался ``None``.
        """
        if obj is None:
            raise RuntimeError(f"{what} недоступен")
        return obj

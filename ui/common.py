# -*- coding: utf-8 -*-
"""Общие хелперы для UI-модулей и миксинов «Сметчик PRO»."""
import os
import sys
import getpass
import re
import math

from PyQt6.QtWidgets import QTableWidgetItem
from PyQt6.QtCore import Qt

from app_logging import get_logger

logger = get_logger("app")


def _cell(value, right_align=False, decimals=None):
    """Создаёт ячейку таблицы QTableWidget из значения.

    Args:
        value: любое значение; приводится к строке. None даёт пустую строку.
        right_align (bool): выровнять содержимое по правому краю (для чисел).
        decimals (int | None): если задано и значение приводится к конечному
            числу — форматирует с этим числом знаков (цены — 2, нормы — 3).
            None сохраняет прежнее поведение (str(value)): единый формат
            «в 2 знака» обрезал бы третий знак норм расхода, а правка
            соседней ячейки прочитала бы обрезанное значение и записала в БД.

    Returns:
        QTableWidgetItem: готовая ячейка для вставки в таблицу.
    """
    if value is None:
        text = ""
    elif decimals is not None:
        try:
            num = float(value)
        except (TypeError, ValueError):
            text = str(value)
        else:
            text = f"{num:.{int(decimals)}f}" if math.isfinite(num) else str(value)
    else:
        text = str(value)
    item = QTableWidgetItem(text)
    if right_align:
        item.setTextAlignment(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
    return item


def _series_value(series, column: str):
    """Возвращает значение колонки из строки DataFrame (``pd.Series``).

    В pandas 3.0 ``Series.__getitem__`` возвращает объединение типов
    (``Series | ndarray | Any``), из-за чего ``int(x['id'])`` и
    ``float(x['price_1'])`` не проходят проверку типов. Метод ``item()``
    даёт скаляр и корректно типизирован.

    Args:
        series: Строка DataFrame (``pd.Series``).
        column (str): Имя колонки.

    Returns:
        Значение ячейки в виде скаляра.
    """
    return series[column].item()


def _item(table, row: int, col: int):
    """Возвращает ячейку таблицы, сужая тип до не-None.

    ``QTableWidget.item()`` в типах PyQt6 объявлен как возвращающий
    ``QTableWidgetItem | None``. Все ячейки в приложении создаются заранее
    (при заполнении таблицы), поэтому ``None`` здесь означает ошибку
    заполнения, а не штатную ситуацию.

    Args:
        table: Таблица (QTableWidget или QTableView).
        row (int): Номер строки.
        col (int): Номер столбца.

    Returns:
        QTableWidgetItem: Ячейка с типом, исключающим ``None``.

    Raises:
        RuntimeError: Если ячейка не найдена.
    """
    item = table.item(row, col)
    if item is None:
        raise RuntimeError(f"Ячейка [{row}, {col}] не найдена")
    return item


def _parse_number_or_none(text):
    """Возвращает float, если текст корректно парсится как число, иначе None.

    Пустая строка тоже считается некорректной (``None``): очистка ячейки
    цены/нормы не должна молча превращаться в ноль. Экспоненциальная запись
    («1e», «1e10», «1E5») и прочие нечисловые наборы символов отклоняются:
    ``float()`` спокойно превращает «1e10» в 10000000000.0, что для сметы
    выглядит как опечатка пользователя.

    Разрешены: знак, цифры, один десятичный разделитель (``.`` или ``,``),
    пробелы/неразрывные пробелы как разделители разрядов.

    Args:
        text: текст из ячейки таблицы (str, число или None).

    Returns:
        float или None: число, если оно распознано, иначе None.
    """
    s = str(text if text is not None else "").strip()
    if not s:
        return None
    s = s.replace(",", ".").replace("\xa0", "").replace(" ", "")
    if not re.fullmatch(r"[+-]?(?:\d+(?:\.\d*)?|\.\d+)", s):
        return None
    try:
        num = float(s)
    except ValueError:
        return None
    # Бесконечность и NaN в смету не пишем.
    if not math.isfinite(num):
        return None
    return num


def _restore_item_text(table, row: int, col: int, text: str):
    """Восстанавливает текст ячейки без порождения сигнала cellChanged.

    Args:
        table: таблица (QTableWidget).
        row (int): номер строки.
        col (int): номер столбца.
        text (str): прежний текст ячейки.
    """
    item = table.item(row, col)
    if item is None:
        return
    table.blockSignals(True)
    item.setText(text)
    table.blockSignals(False)


def _get_base_dir() -> str:
    """Возвращает базовую директорию приложения (для settings.json и папок db/export).

    Приоритет — текущая рабочая директория. Если она недоступна (например, exe
    запущен из удалённой, переименованной или отключённой сетевой папки, из-за
    чего os.getcwd() бросает OSError), откатываемся к папке рядом с исполняемым
    файлом или скриптом, чтобы приложение не падало на старте.
    """
    try:
        return os.getcwd()
    except OSError:
        base = (os.path.dirname(sys.executable)
                if getattr(sys, "frozen", False)
                else os.path.dirname(os.path.abspath(__file__)))
        logger.warning("os.getcwd() недоступен, используется базовая директория: %s", base)
        return base


def _is_dir_writable(path: str) -> bool:
    """Проверяет, доступна ли директория для записи (создаёт её при необходимости).

    Используется при загрузке настроек: если путь из settings.json указывает на
    недоступную папку (нет прав, отключённый сетевой/съёмный диск и т. п.),
    приложение не должно использовать её — иначе падает на создании БД.

    Args:
        path (str): путь к проверяемой директории.

    Returns:
        bool: True, если директорию можно создать/в неё можно писать.
    """
    if not path:
        return False
    try:
        os.makedirs(path, exist_ok=True)
        # os.access на Windows не всегда надёжен — проверяем запись тестовым файлом
        probe = os.path.join(path, ".smeta_write_test.tmp")
        with open(probe, "w") as f:
            f.write("")
        os.remove(probe)
        return True
    except OSError:
        return False


# ---------------------------------------------------------------------------
# Пользовательские пути для локальных файлов
# ---------------------------------------------------------------------------

def _user_suffix() -> str:
    """Возвращает короткое допустимое имя пользователя для суффикса файлов."""
    try:
        user = getpass.getuser()
    except Exception:
        user = os.environ.get("USERNAME") or os.environ.get("USER") or "default"
    # санитизация: только буквы, цифры, дефис, подчёркивание
    return "".join(ch if ch.isalnum() or ch in "-_" else "_" for ch in user)

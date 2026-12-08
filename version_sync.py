# -*- coding: utf-8 -*-
"""
version_sync.py
Синхронизация номера версии в README.md с единственным источником истины —
константой ``APP_VERSION`` из ``constants.py``.

Номер версии в проекте задаётся только в ``constants.py``; заголовок окна,
диалог «О программе» и bat-скрипты сборки читают его оттуда. README.md —
статический текст, поэтому версию в нём обновляет эта функция (вызывается
при запуске приложения).
"""
import os
import re
import sys
from typing import Optional

from constants import APP_VERSION
from app_logging import get_logger

logger = get_logger("version_sync")

README_NAME = "README.md"

# «# Сметчик PRO 5.4.7» — заголовок README.
_HEADER_RE = re.compile(r"(^#[ \t]*Сметчик[ \t]+PRO[ \t]+)(\d+\.\d+\.\d+)", re.MULTILINE)
# «    Версия: 5.4.7» — строка с версией в конце файла.
_VERSION_LINE_RE = re.compile(r"(^[ \t]*Версия:[ \t]*)(\d+\.\d+\.\d+)", re.MULTILINE)


def readme_path() -> str:
    """Возвращает путь к README.md рядом с модулями приложения.

    В собранном через PyInstaller exe модули лежат во временной папке
    распаковки, поэтому там README не ищется — используется папка рядом
    с исполняемым файлом.
    """
    if getattr(sys, "frozen", False):
        base = os.path.dirname(sys.executable)
    else:
        base = os.path.dirname(os.path.abspath(__file__))
    return os.path.join(base, README_NAME)


def sync_readme_version(path: Optional[str] = None,
                        version: Optional[str] = None) -> bool:
    """Проставляет актуальный номер версии в README.md.

    Заменяет номер в заголовке («# Сметчик PRO X.Y.Z») и в строке
    «Версия: X.Y.Z». Файл перезаписывается только при реальном изменении,
    поэтому повторные вызовы (на каждый запуск) не трогают файл и не меняют
    его дату модификации. Кодировка и переводы строк сохраняются как есть
    (файл читается и пишется побайтово).

    Args:
        path (str | None): путь к README.md; по умолчанию — рядом с модулями.
        version (str | None): версия для подстановки; по умолчанию APP_VERSION.

    Returns:
        bool: True, если файл был изменён; False — если уже актуален,
            отсутствует или недоступен для записи.
    """
    target = path or readme_path()
    new_version = version or APP_VERSION

    if not os.path.exists(target):
        # В собранном exe README может не поставляться — это не ошибка.
        logger.debug("README.md не найден, синхронизация версии пропущена: %s", target)
        return False

    try:
        with open(target, "rb") as f:
            raw = f.read()
        text = raw.decode("utf-8")
    except (OSError, UnicodeDecodeError):
        logger.exception("Не удалось прочитать README.md: %s", target)
        return False

    updated = _HEADER_RE.sub(rf"\g<1>{new_version}", text)
    updated = _VERSION_LINE_RE.sub(rf"\g<1>{new_version}", updated)

    if updated == text:
        return False

    try:
        with open(target, "wb") as f:
            f.write(updated.encode("utf-8"))
    except OSError:
        logger.exception("Не удалось записать README.md: %s", target)
        return False

    logger.info("Версия в README.md обновлена: %s", new_version)
    return True

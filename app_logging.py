# -*- coding: utf-8 -*-
"""
app_logging.py
Централизованная настройка логирования приложения «Сметчик PRO».

Логи пишутся в файл ``smeta.log`` в рабочей папке приложения (рядом с
``settings.json``). Используется стандартный модуль ``logging``; повторный
вызов ``setup_logging()`` не дублирует обработчики.
"""
import logging
import os

LOG_FILE = "smeta.log"
LOGGER_NAME = "smeta"

_configured = False


def setup_logging(log_dir: str = None, level: int = logging.INFO) -> logging.Logger:
    """Настраивает корневой логгер приложения (файл + консоль).

    Повторные вызовы безопасны: обработчики добавляются только один раз.

    Args:
        log_dir (str, optional): папка для файла лога. По умолчанию — текущая
            рабочая папка приложения.
        level (int): уровень логирования (по умолчанию ``logging.INFO``).

    Returns:
        logging.Logger: настроенный логгер приложения.
    """
    global _configured
    logger = logging.getLogger(LOGGER_NAME)
    if _configured:
        return logger

    logger.setLevel(level)
    logger.propagate = False

    fmt = logging.Formatter(
        "%(asctime)s [%(levelname)s] %(name)s: %(message)s",
        datefmt="%Y-%m-%d %H:%M:%S",
    )

    # Файловый обработчик
    try:
        base_dir = log_dir or os.getcwd()
        os.makedirs(base_dir, exist_ok=True)
        file_handler = logging.FileHandler(
            os.path.join(base_dir, LOG_FILE), encoding="utf-8"
        )
        file_handler.setFormatter(fmt)
        logger.addHandler(file_handler)
    except OSError:
        # Если файл лога недоступен — работаем без него, не роняя приложение
        pass

    # Консольный обработчик (полезен при запуске из исходников)
    try:
        stream_handler = logging.StreamHandler()
        stream_handler.setFormatter(fmt)
        logger.addHandler(stream_handler)
    except Exception:  # noqa: BLE001 - консоль может отсутствовать в windowed-режиме
        pass

    _configured = True
    return logger


def get_logger(name: str = None) -> logging.Logger:
    """Возвращает логгер приложения (при необходимости — с именем подмодуля).

    Если ``setup_logging()`` ещё не вызывался, вызывает его автоматически
    (без лог-файла, только консоль), чтобы логи не терялись при любом
    порядке импортов модулей.

    Args:
        name (str, optional): имя подмодуля (например, ``"db_manager"``).

    Returns:
        logging.Logger: логгер с общим префиксом ``smeta``.
    """
    if not _configured:
        setup_logging()
    if name:
        return logging.getLogger(f"{LOGGER_NAME}.{name}")
    return logging.getLogger(LOGGER_NAME)

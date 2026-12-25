# -*- coding: utf-8 -*-
"""Настройка pytest: пути импорта и окружение для Qt-тестов."""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

# Тесты GUI не должны требовать дисплей: Qt работает на offscreen-платформе.
os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

# Явная регистрация плагина pytest-qt (фикстура qtbot). Автозагрузка плагинов
# отключена в CI-окружении из-за конфликта libtmux с pytest>=9, поэтому
# подключаем модуль плагина напрямую.
pytest_plugins = ["pytestqt.plugin"]

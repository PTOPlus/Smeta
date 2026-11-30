# -*- coding: utf-8 -*-
"""Настройка путей для pytest: добавляет папку smeta в sys.path."""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

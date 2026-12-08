# -*- coding: utf-8 -*-
"""Тесты синхронизации номера версии в README.md (version_sync.py)."""
import os

import pytest

import version_sync


@pytest.fixture
def readme(tmp_path):
    """Создаёт временный README.md с устаревшей версией."""
    path = tmp_path / "README.md"
    path.write_text(
        "# Сметчик PRO 1.0.0\n\n"
        "Текст README.\n\n"
        "    Версия: 1.0.0\n"
        "   Разработчик: @pto_plus\n",
        encoding="utf-8",
    )
    return str(path)


def test_sync_updates_header_and_line(readme):
    assert version_sync.sync_readme_version(readme, version="5.4.7") is True
    with open(readme, "rb") as f:
        text = f.read().decode("utf-8")
    assert "# Сметчик PRO 5.4.7" in text
    assert "Версия: 5.4.7" in text
    assert "1.0.0" not in text


def test_sync_is_idempotent(readme):
    assert version_sync.sync_readme_version(readme, version="5.4.7") is True
    mtime = os.path.getmtime(readme)
    # Повторный вызов не должен менять файл.
    assert version_sync.sync_readme_version(readme, version="5.4.7") is False
    assert os.path.getmtime(readme) == mtime


def test_sync_missing_file_returns_false(tmp_path):
    missing = os.path.join(str(tmp_path), "absent.md")
    assert version_sync.sync_readme_version(missing, version="5.4.7") is False


def test_sync_preserves_other_content(readme):
    version_sync.sync_readme_version(readme, version="5.4.7")
    with open(readme, encoding="utf-8") as f:
        text = f.read()
    assert "Текст README." in text
    assert "Разработчик: @pto_plus" in text


def test_readme_path_uses_exe_dir_when_frozen(tmp_path, monkeypatch):
    """В собранном exe README ищется рядом с исполняемым файлом."""
    monkeypatch.setattr(version_sync.sys, "frozen", True, raising=False)
    monkeypatch.setattr(version_sync.sys, "executable",
                        str(tmp_path / "Smetchik.exe"))
    assert version_sync.readme_path() == os.path.join(str(tmp_path), "README.md")

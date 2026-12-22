# -*- coding: utf-8 -*-
"""Тесты проверки числового ввода в справочнике и смете (app.py)."""
import app


class TestParseNumberOrNone:
    """_parse_number_or_none: буквы и экспонента отклоняются."""

    def test_exponential_notation_rejected(self):
        # float() превращает «1e10» в 10000000000.0 — ввод отклоняется.
        assert app._parse_number_or_none("1e") is None
        assert app._parse_number_or_none("1e10") is None
        assert app._parse_number_or_none("1E5") is None
        assert app._parse_number_or_none("1.5e3") is None

    def test_letters_and_tokens_rejected(self):
        for text in ("abc", "1abc", "nan", "inf", "0x10", "1.2.3"):
            assert app._parse_number_or_none(text) is None

    def test_empty_rejected(self):
        assert app._parse_number_or_none("") is None
        assert app._parse_number_or_none(None) is None

    def test_plain_numbers_accepted(self):
        assert app._parse_number_or_none("12") == 12.0
        assert app._parse_number_or_none("12,5") == 12.5
        assert app._parse_number_or_none("1 000") == 1000.0
        assert app._parse_number_or_none("3.") == 3.0
        assert app._parse_number_or_none(".5") == 0.5
        assert app._parse_number_or_none("-2") == -2.0
        assert app._parse_number_or_none("0") == 0.0

    def test_non_finite_rejected(self):
        assert app._parse_number_or_none("1e999") is None
"""Smoke tests for the phone and woreda normalisers in src/master_clean.py.

All numbers are synthetic placeholders, not real phone numbers.
"""
import pytest

from src.master_clean import clean_all


@pytest.fixture
def cleaner():
    return clean_all()


@pytest.mark.parametrize(
    "raw, expected",
    [
        ("0911000000", "0911000000"),      # already local format
        ("911000000", "0911000000"),       # leading zero lost
        (911000000.0, "0911000000"),       # read from Excel as a float
        ("+251911000000", "0911000000"),   # international format
        ("251911000000", "0911000000"),    # country code without +
        ("00251911000000", "0911000000"),  # 00 prefix
        ("0911 00 00 00", "0911000000"),   # spaces inside the number
        ("9.11e+08", "0911000000"),        # scientific notation from Excel
        ("0711000000", "0711000000"),      # 07 numbers are kept too
    ],
)
def test_normalize_phone(cleaner, raw, expected):
    assert cleaner.normalize_phone(raw) == expected


@pytest.mark.parametrize("raw", [None, float("nan"), "", "   ", "n/a"])
def test_normalize_phone_empty(cleaner, raw):
    assert cleaner.normalize_phone(raw) is None


def test_normalize_name(cleaner):
    assert cleaner.normalize_name(["Woreda One", "WOREDA  TWO"]) == ["woreda_one", "woreda_two"]

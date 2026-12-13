from datetime import date, datetime

import pytest

from report_collector import parsers


@pytest.mark.parametrize(
    ("value", "expected"),
    [
        ("  Ana   Gutiérrez ", "Ana Gutiérrez"),
        ("A-1", "A-1"),
        (1001, "1001"),
    ],
)
def test_parse_text(value, expected):
    assert parsers.parse_text(value) == expected


@pytest.mark.parametrize(
    ("value", "expected"),
    [
        ("ANA GUTIÉRREZ ", "Ana Gutiérrez"),
        ("juan  pérez", "Juan Pérez"),
    ],
)
def test_parse_name(value, expected):
    assert parsers.parse_name(value) == expected


def test_parse_product():
    assert parsers.parse_product("DETERGENTE 3KG") == "Detergente 3kg"


@pytest.mark.parametrize(
    ("value", "expected"),
    [
        (datetime(2026, 1, 15, 10, 30), date(2026, 1, 15)),
        (date(2026, 1, 15), date(2026, 1, 15)),
        ("15/01/2026", date(2026, 1, 15)),
        ("2026-01-15", date(2026, 1, 15)),
        (" 2026-01-15 ", date(2026, 1, 15)),
    ],
)
def test_parse_date(value, expected):
    assert parsers.parse_date(value) == expected


@pytest.mark.parametrize("value", ["15-01-2026", "31/02/2026", "yesterday"])
def test_parse_date_invalid(value):
    with pytest.raises(ValueError):
        parsers.parse_date(value)


@pytest.mark.parametrize(
    ("value", "expected"),
    [
        (4.33, 4.33),
        (6, 6.0),
        ("$ 1,39", 1.39),
        ("12.5", 12.5),
    ],
)
def test_parse_number(value, expected):
    assert parsers.parse_number(value) == pytest.approx(expected)


def test_parse_number_invalid():
    with pytest.raises(ValueError):
        parsers.parse_number("abc")


@pytest.mark.parametrize(("value", "expected"), [(21, 21), ("18", 18), (3.0, 3)])
def test_parse_quantity(value, expected):
    result = parsers.parse_quantity(value)
    assert result == expected
    assert isinstance(result, int)


@pytest.mark.parametrize("value", [2.5, "2,5"])
def test_parse_quantity_rejects_decimals(value):
    with pytest.raises(ValueError, match="non-integer quantity"):
        parsers.parse_quantity(value)


@pytest.mark.parametrize(
    ("value", "expected"),
    [
        (0.15, 0.15),
        (0, 0.0),
        ("15%", 0.15),
        ("12,5 %", 0.125),
    ],
)
def test_parse_discount(value, expected):
    assert parsers.parse_discount(value) == pytest.approx(expected)


def test_parsers_cover_every_header_field():
    from report_collector.headers import HEADER_ALIASES

    assert set(parsers.PARSERS) == set(HEADER_ALIASES)

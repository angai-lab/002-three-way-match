from datetime import date, datetime
from decimal import Decimal

import pytest

from three_way_match.normalize import header_key, parse_amount, parse_date, parse_integer, parse_text


@pytest.mark.parametrize(
    "value",
    ["2026-11-03", "2026/11/3", "2026.11.03", "2026年11月3日", "２０２６／１１／３", "2026-11-03 00:00:00",
     date(2026, 11, 3), datetime(2026, 11, 3, 9, 30)],
)
def test_date_accepts_common_forms(value):
    assert parse_date(value) == date(2026, 11, 3)


@pytest.mark.parametrize("value", ["2026/11/31", "11/3", "令和8年11月3日", "あした", "20261103", 45999])
def test_date_rejects_what_it_cannot_read(value):
    with pytest.raises(ValueError):
        parse_date(value)


@pytest.mark.parametrize(
    "value, expected",
    [
        ("1200", "1200"), ("1,200", "1200"), ("¥1,200", "1200"), ("\\660", "660"), ("￥１，２００", "1200"),
        ("1200円", "1200"), ("９８０", "980"), ("△800", "-800"), ("▲800", "-800"), ("(800)", "-800"),
        ("-800", "-800"), ("－800", "-800"), ("12.5", "12.5"), (1200, "1200"), (1200.0, "1200"),
        (0.1, "0.1"), (Decimal("3.30"), "3.30"), (" 1 200 ", "1200"),
    ],
)
def test_amount_normalizes(value, expected):
    assert parse_amount(value) == Decimal(expected)


@pytest.mark.parametrize("value", ["未定", "abc", "1,2,3.4.5", "1200-", "--5", "1e3", "", True, float("nan"), float("inf")])
def test_amount_rejects(value):
    with pytest.raises(ValueError):
        parse_amount(value)


def test_amount_does_not_use_binary_float():
    assert parse_amount(0.1) + parse_amount(0.2) == Decimal("0.3")


def test_integer():
    assert parse_integer("１２") == 12
    with pytest.raises(ValueError):
        parse_integer("1.5")


def test_text_keeps_slip_numbers_readable():
    assert parse_text(1001.0) == "1001"
    assert parse_text("  A-1 ") == "A-1"
    assert parse_text("007") == "007"


def test_header_key_ignores_width_and_spaces():
    assert header_key(" 伝票 No ") == header_key("伝票Ｎｏ") == "伝票No"


# ここから下は このツールで足した型
def test_quantity_allows_decimals_and_code_ignores_width():
    from decimal import Decimal

    from three_way_match.normalize import parse_code, parse_quantity

    assert parse_quantity("12.5") == Decimal("12.5")
    assert parse_quantity("１，２００") == Decimal(1200)
    assert parse_code(" ＰＯ－1101 ") == "PO-1101"
    assert parse_code(1001.0) == "1001"
    # 大文字小文字までは同じと見なさない
    assert parse_code("po-1101") != parse_code("PO-1101")

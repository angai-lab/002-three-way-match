"""セルの値を、型ごとに決まった形へそろえる。

読めない値は推測で直さず ValueError にする。直すのは人の仕事。
"""

from __future__ import annotations

import math
import re
import unicodedata
from datetime import date, datetime
from decimal import Decimal, InvalidOperation

_DATE_RE = re.compile(
    r"^(\d{4})[-/.年](\d{1,2})[-/.月](\d{1,2})日?(?:[ T]\d{1,2}:\d{2}(?::\d{2})?)?$"
)
_NUMBER_RE = re.compile(r"^-?\d+(\.\d+)?$")


def nfkc(value: str) -> str:
    return unicodedata.normalize("NFKC", value).strip()


# 仕入先の名前を比べるときに外す、会社の種類。NFKC のあとの形で書く(㈱ は (株) になる)
_CORPORATE = re.compile(r"株式会社|有限会社|合同会社|合資会社|合名会社|\((?:株|有|同|資|名)\)")


def supplier_key(value: str) -> str:
    """仕入先の名前を比べるための形。発注の記録は略称、請求書は正式名、という違いで食い違いと言わないため。

    外すのは空白と会社の種類だけ。それ以外の違い(支店名・旧社名・敬称)は推測でそろえず、設定の [suppliers] に書かせる。
    """
    return _CORPORATE.sub("", re.sub(r"\s+", "", nfkc(value)))


def is_blank(value) -> bool:
    return value is None or (isinstance(value, str) and value.strip() == "")


def parse_date(value) -> date:
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    text = nfkc(str(value))
    m = _DATE_RE.match(text)
    if not m:
        raise ValueError(
            f"「{value}」を日付として読めません。2026-11-03 か 2026/11/3 の形にしてください。"
        )
    y, mo, d = (int(g) for g in m.groups())
    try:
        return date(y, mo, d)
    except ValueError:
        raise ValueError(f"「{value}」は存在しない日付です。") from None


def _to_decimal(value, kind: str) -> Decimal:
    # bool は int の一種なので、先に弾かないと TRUE が 1 円になる
    if isinstance(value, bool):
        raise ValueError(f"「{value}」を{kind}として読めません。")
    if isinstance(value, int):
        return Decimal(value)
    if isinstance(value, float):
        if not math.isfinite(value):
            raise ValueError(f"「{value}」を{kind}として読めません。")
        # float を直接 Decimal にすると 0.1 が 0.1000000000000000055… になる
        dec = Decimal(repr(value))
    elif isinstance(value, Decimal):
        dec = value
    else:
        text = nfkc(str(value)).replace(",", "").replace(" ", "")
        text = text.replace("¥", "").replace("\\", "").removesuffix("円")
        negative = False
        if text.startswith(("△", "▲")):
            negative, text = True, text[1:]
        elif text.startswith("(") and text.endswith(")"):
            negative, text = True, text[1:-1]
        if not _NUMBER_RE.match(text):
            raise ValueError(
                f"「{value}」を{kind}として読めません。数字だけ(例: 1200 や 1,200)にしてください。"
            )
        try:
            dec = Decimal(text)
        except InvalidOperation:
            raise ValueError(f"「{value}」を{kind}として読めません。") from None
        if negative:
            dec = -dec
    if dec == dec.to_integral_value():
        dec = dec.quantize(Decimal(1))
    return dec


def parse_amount(value) -> Decimal:
    return _to_decimal(value, "金額")


def parse_integer(value) -> int:
    dec = _to_decimal(value, "整数")
    if dec != dec.to_integral_value():
        raise ValueError(f"「{value}」は整数ではありません。")
    return int(dec)


def parse_text(value) -> str:
    if isinstance(value, float) and value.is_integer():
        # Excel は「1001」という伝票番号を 1001.0 として返すことがある
        return str(int(value))
    if isinstance(value, datetime):
        return value.isoformat(sep=" ")
    return str(value).strip()


def parse_quantity(value) -> Decimal:
    # 数量は 0.5 箱や 12.5 m があり得るので整数に限らない
    return _to_decimal(value, "数量")


def parse_code(value) -> str:
    """発注番号・商品コード。全角半角と前後の空白の違いだけを吸収する。

    大文字小文字やハイフンの有無までそろえると、別の商品を同じと見なすおそれがあるので触らない。
    """
    return nfkc(parse_text(value))


PARSERS = {
    "date": parse_date,
    "amount": parse_amount,
    "integer": parse_integer,
    "text": parse_text,
    "quantity": parse_quantity,
    "code": parse_code,
}


def header_key(value) -> str:
    """見出しの比較用。全角半角・前後や途中の空白の違いを無視する。"""
    if value is None:
        return ""
    return re.sub(r"\s+", "", unicodedata.normalize("NFKC", str(value)))

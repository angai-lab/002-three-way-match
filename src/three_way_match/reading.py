"""AI が請求書(PDF・画像・メール)から読み取った表を、請求書自身の合計で検算する。

読み取りは間違えることがある。行が1つ抜けても、数字が1桁違っても、照合はそのまま進んでしまう。
請求書には小計・消費税・合計が書いてあるので、それを控えておき、読み取った明細の合計と突き合わせる。
合わない読み取りは照合に入れない(読めないファイルと同じ扱いにする)。
"""

from __future__ import annotations

from dataclasses import dataclass
from decimal import Decimal

from .config import Config
from .normalize import header_key, is_blank, parse_amount, parse_integer
from .readers import FileRejected, read_table

HEADERS = {
    "file": "読み取りファイル",
    "source": "元の請求書",
    "rows": "明細行数",
    "subtotal": "税抜小計",
    "tax": "消費税",
    "total": "税込合計",
}


class TotalsError(Exception):
    """合計の控えそのものが読めない。照合を始めない。"""


@dataclass(frozen=True)
class Totals:
    file: str
    source: str
    rows: int
    subtotal: Decimal
    tax: Decimal
    total: Decimal


def load_totals(cfg: Config) -> tuple[dict[str, Totals], bytes | None]:
    """合計の控えを読む。ファイルが無ければ空(CSV や Excel で届いた明細だけの業務)。"""
    path = cfg.reading_totals
    if not path.is_file() or path.is_symlink():
        return {}, None
    data = path.read_bytes()
    name = path.name
    try:
        header, body = read_table(path, data, cfg)
    except FileRejected as e:
        raise TotalsError(f"合計の控え({name})を読めません: {e}") from None
    index = {header_key(h): i for i, h in enumerate(header)}
    missing = [label for label in HEADERS.values() if header_key(label) not in index]
    if missing:
        raise TotalsError(
            f"合計の控え({name})に必要な見出しがありません: {'・'.join(missing)}。"
            f"見出しは {'・'.join(HEADERS.values())} の6つです。"
        )
    col = {key: index[header_key(label)] for key, label in HEADERS.items()}
    totals: dict[str, Totals] = {}
    for rowno, row in body:
        if len(row) > len(header):
            raise TotalsError(f"合計の控え({name})の {rowno}行目: {too_many_columns(len(header), len(row))}")
        cell = lambda key: row[col[key]] if col[key] < len(row) else None  # noqa: E731
        if is_blank(cell("file")):
            raise TotalsError(f"合計の控え({name})の {rowno}行目: 「読み取りファイル」が空です。")
        file = str(cell("file")).strip()
        try:
            entry = Totals(
                file,
                "" if is_blank(cell("source")) else str(cell("source")).strip(),
                parse_integer(cell("rows")),
                parse_amount(cell("subtotal")),
                parse_amount(cell("tax")),
                parse_amount(cell("total")),
            )
        except (ValueError, TypeError) as e:
            # 空欄を 0 と読まない。請求書から読めなかった数字は、人が原本を見て埋める
            raise TotalsError(
                f"合計の控え({name})の {rowno}行目({file}): 数字を読めません({e})。"
                "請求書を見て、明細行数・税抜小計・消費税・税込合計を埋めてください。"
            ) from None
        if file in totals:
            raise TotalsError(f"合計の控え({name})に「{file}」が2回あります。1つの読み取りファイルにつき1行にしてください。")
        totals[file] = entry
    return totals, data


def too_many_columns(width: int, actual: int) -> str:
    """見出しより列の多い行の、理由と直し方。"""
    return (
        f"列の数が見出しより多い行です(見出し {width}列、この行 {actual}列)。"
        "金額などの値にカンマが入っていて、引用符で囲まれていない可能性があります。"
        "値を引用符で囲むか、値の中のカンマを外してください。同じファイルのほかの行も確かめてください。"
    )


def check(entry: Totals, body, amount_index: int, width: int) -> str | None:
    """読み取った表が請求書の合計と合うか。合わなければ理由を返す。"""
    where = f"(元の請求書: {entry.source})" if entry.source else ""
    if entry.subtotal + entry.tax != entry.total:
        return (
            f"合計の控えの数字が合いません{where}: 税抜小計 {entry.subtotal} + 消費税 {entry.tax} が、税込合計 {entry.total} になりません。"
            "請求書を見て、控えを確かめてください。"
        )
    if len(body) != entry.rows:
        return (
            f"読み取った明細が {len(body)}行で、請求書の明細行数 {entry.rows} と合いません{where}。"
            "行が抜けているか、余分に読んでいます。請求書と見比べてください。"
        )
    total = Decimal(0)
    for rowno, row in body:
        if len(row) > width:
            # 列がずれたまま足すと、「小計と合わない」という的外れな理由になる
            return f"{rowno}行目は、{too_many_columns(width, len(row))}{where}"
        cell = row[amount_index] if amount_index < len(row) else None
        try:
            if is_blank(cell):
                raise ValueError("空です")
            total += parse_amount(cell)
        except ValueError:
            return f"{rowno}行目の金額を読めないため、請求書の小計と比べられません{where}。請求書を見て金額を埋めてください。"
    if total != entry.subtotal:
        return (
            f"読み取った明細の金額の合計 {total} が、請求書の税抜小計 {entry.subtotal} と合いません(差 {total - entry.subtotal}){where}。"
            "どこかの行の読み取りが違っています。請求書と見比べて、読み取りファイルを直してください。"
        )
    return None

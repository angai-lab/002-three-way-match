"""CSV の形の崩れ(囲まれていないカンマ、閉じていない引用符)で、値や行を知らせずに落とさない。

conftest の書き出しは値を自動で囲むので、ここでは CSV の文字をそのまま書く。
"""

import re
import zipfile

import pytest
from conftest import DELIVERY_HEADER, INVOICE_HEADER, ORDER_HEADER, delivery, invoice, order
from openpyxl import Workbook

TOTALS_HEADER = ["読み取りファイル", "元の請求書", "明細行数", "税抜小計", "消費税", "税込合計"]


def raw(ws, where, header, *lines):
    path = ws.input / where
    path.write_text("\n".join([",".join(header), *lines]) + "\n", encoding="utf-8")


def two_orders(ws):
    ws.orders(order("PO-1", "A"), order("PO-2", "B"))
    ws.deliveries(delivery("D-1", "PO-1", "A"), delivery("D-2", "PO-2", "B"))


def categories(ws):
    return [(r["出所ファイル"], r["行番号"], r["理由の種類"]) for r in ws.read("rejected.csv")]


# --- 見出しより列の多い行 ---------------------------------------------------------------

def test_unquoted_comma_in_the_amount_is_not_a_price_difference(ws):
    """囲まれていない 1,000 は 1 と 000 に割れる。金額 1 円の「金額差」と言わず、分からないと言う。"""
    two_orders(ws)
    raw(ws, "invoices/i.csv", INVOICE_HEADER,
        "INV-1,PO-1,A,サンプル商事,10,100,1,000", "INV-1,PO-2,B,サンプル商事,10,100,1000")
    assert ws.run() == 1
    res = ws.result()
    assert (res[("PO-1", "A")]["判定"], res[("PO-1", "A")]["差異"]) == ("確認不能", "")
    assert res[("PO-2", "B")]["判定"] == "一致"
    assert categories(ws) == [("invoices/i.csv", "2", "列数超過")]
    assert "見出し 7列、この行 8列" in ws.read("rejected.csv")[0]["理由"]


def test_extra_line_that_shifted_never_leaves_a_match(ws):
    """発注番号より左で割れた行。番号を見失って外すだけだと、残りの行だけで「一致」と出てしまう。"""
    two_orders(ws)
    raw(ws, "invoices/i.csv", INVOICE_HEADER,
        "INV-1,PO-1,A,サンプル商事,10,100,1000",
        "INV-2,控,PO-1,A,サンプル商事,5,100,500",
        "INV-1,PO-2,B,サンプル商事,10,100,1000")
    assert ws.run() == 1
    res = ws.result()
    assert res[("PO-1", "A")]["判定"] == "確認不能"
    assert "除外された行" in res[("PO-1", "A")]["説明"]
    assert res[("PO-2", "B")]["判定"] == "一致"


def test_shifted_line_does_not_create_a_combination_that_does_not_exist(ws):
    two_orders(ws)
    raw(ws, "invoices/i.csv", INVOICE_HEADER,
        "INV-1,PO-1,A,サンプル商事,10,100,1000", "INV-1,PO-2,B,サンプル商事,10,100,1000",
        "INV-3,控,PO-9,Z,サンプル商事,5,100,500")
    assert ws.run() == 1
    assert set(ws.result()) == {("PO-1", "A"), ("PO-2", "B")}
    assert categories(ws) == [("invoices/i.csv", "4", "列数超過")]


@pytest.mark.parametrize("where, header, line", [
    ("orders/o.csv", ORDER_HEADER, "PO-1,A,品物, 大,サンプル商事,10,100"),
    ("deliveries/d.csv", DELIVERY_HEADER, "D-1,PO-1,A,1,000"),
    ("deliveries/d.csv", DELIVERY_HEADER, "D-1,PO-1,A,10,"),  # はみ出した分が空
])
def test_wide_lines_in_orders_and_deliveries(ws, where, header, line):
    ws.orders(order())
    ws.deliveries(delivery())
    ws.invoices(invoice())
    raw(ws, where, header, line)
    assert ws.run() == 1
    assert ws.one()["判定"] == "確認不能"
    assert categories(ws) == [(where, "2", "列数超過")]


def test_narrow_lines_are_read_with_blanks(ws):
    """行末の空欄が省かれただけの行は落とさない。必須の値が足りなければ、いつもの理由で外れる。"""
    ws.orders(order())
    ws.deliveries(delivery())
    raw(ws, "invoices/i.csv", INVOICE_HEADER + ["備考"], "INV-1,PO-1,A,サンプル商事,10,100,1000")
    assert ws.run() == 0
    assert ws.one()["判定"] == "一致"


def test_xlsx_notes_outside_the_header_do_not_reject_the_line(ws):
    ws.orders(order())
    ws.deliveries(delivery())
    wb = Workbook()
    wb.active.append(INVOICE_HEADER)
    wb.active.append(["INV-1", "PO-1", "A", "サンプル商事", 10, 100, 1000, None, "欄外のメモ"])
    wb.save(ws.root / "i.xlsx")
    # 表の幅の記録(dimension)が無いブックでは、openpyxl は行ごとに違う長さで返す。欄外のメモで行だけが長くなる
    with zipfile.ZipFile(ws.root / "i.xlsx") as src, zipfile.ZipFile(ws.input / "invoices" / "i.xlsx", "w") as dest:
        for name in src.namelist():
            data = src.read(name)
            if name == "xl/worksheets/sheet1.xml":
                data, removed = re.subn(rb"<dimension[^>]*/>", b"", data)
                assert removed == 1
            dest.writestr(name, data)
    assert ws.run() == 0
    assert ws.one()["判定"] == "一致"


# --- 読み取りの表と合計の控え -----------------------------------------------------------

def test_wide_line_in_a_reading_says_so(ws):
    """列がずれたまま足して「小計と合わない」と言うと、直す場所が分からない。"""
    two_orders(ws)
    raw(ws, "invoices/read_a.csv", INVOICE_HEADER, "INV-1,PO-1,A,サンプル商事,10,100,1,000")
    raw(ws, "invoice_totals.csv", TOTALS_HEADER, "read_a.csv,a.pdf,1,1000,100,1100")
    assert ws.run() == 1
    assert {r["判定"] for r in ws.read("match_result.csv")} == {"確認不能"}
    rejected = ws.read("rejected.csv")
    assert [r["理由の種類"] for r in rejected] == ["読み取り不一致"]
    assert "2行目は、列の数が見出しより多い" in rejected[0]["理由"]


def test_wide_line_in_the_totals_stops_the_run(ws, capsys):
    two_orders(ws)
    raw(ws, "invoices/read_a.csv", INVOICE_HEADER, "INV-1,PO-1,A,サンプル商事,10,100,1000")
    raw(ws, "invoice_totals.csv", TOTALS_HEADER, "read_a.csv,a.pdf,1,1,000,100,1100")
    assert ws.run() == 2
    assert "列の数が見出しより多い" in capsys.readouterr().err
    assert not ws.out.exists()


# --- 引用符の対応 -----------------------------------------------------------------------

@pytest.mark.parametrize("lines", [
    # 閉じ忘れが1つ
    ['INV-1,PO-1,A,"サンプル商事,10,100,1000', "INV-1,PO-1,A,サンプル商事,5,100,500", "INV-1,PO-2,B,サンプル商事,10,100,1000"],
    # ちょうど2つ: 対になるので、csv の誤りにはならない。間の行が消え、残りだけで「一致」と出ていた
    ["INV-1,PO-1,A,サンプル商事,10,100,1000", 'INV-1,PO-2,B,サンプル商事,10,100,1000,"控え', 'INV-2,PO-1,A,サンプル商事,5,100,500,"'],
    # 閉じ忘れが多い: 飲み込んだカンマが、改行の無い値にも分かれて入る
    ["INV-1,PO-1,A,サンプル商事,10,100,1000", '"INV-1,PO-2,B,サンプル商事","10,100,1000,', 'INV-2","PO-1,A,サンプル商事",5,100,500,'],
    # 最後の行の閉じ忘れ: 飲み込む行は無いが、値が途中で切れたのかどうか分からない
    ["INV-1,PO-1,A,サンプル商事,10,100,1000", 'INV-1,PO-2,B,サンプル商事,10,100,1000,"控え'],
])
def test_unclosed_quotes_never_leave_a_match(ws, lines):
    two_orders(ws)
    raw(ws, "invoices/i.csv", INVOICE_HEADER + ["備考"], *lines)
    assert ws.run() == 1
    assert {r["判定"] for r in ws.read("match_result.csv")} == {"確認不能"}
    assert categories(ws) == [("invoices/i.csv", "", "ファイル除外")]
    assert "引用符" in ws.read("rejected.csv")[0]["理由"]


def test_unclosed_quote_in_the_totals_stops_the_run(ws, capsys):
    two_orders(ws)
    raw(ws, "invoices/read_a.csv", INVOICE_HEADER, "INV-1,PO-1,A,サンプル商事,10,100,1000")
    raw(ws, "invoice_totals.csv", TOTALS_HEADER, 'read_a.csv,a.pdf,1,1000,100,1100', 'read_b.csv,"b.pdf,1,1000,100,1100')
    assert ws.run() == 2
    assert "引用符" in capsys.readouterr().err


def test_correctly_quoted_values_are_still_read(ws):
    ws.orders(order(name="1行目\n2行目"), order("PO-2", "B", name='通称 "角", 大'))
    ws.deliveries(delivery(), delivery("D-2", "PO-2", "B"))
    ws.invoices(invoice(amount="1,000"), invoice("INV-1", "PO-2", "B"))
    assert ws.run() == 0
    assert {r["判定"] for r in ws.read("match_result.csv")} == {"一致"}


def test_shape_errors_do_not_leak_values(ws, capsys):
    ws.orders(order("SECRET-PO", "A"))
    ws.deliveries(delivery("D-1", "SECRET-PO", "A"))
    raw(ws, "invoices/i.csv", INVOICE_HEADER, "INV-1,SECRET-PO,A,ひみつ商店,10,100,987,654")
    raw(ws, "invoices/j.csv", INVOICE_HEADER, 'INV-2,SECRET-PO,A,"ひみつ商店,10,100,1000')
    assert ws.run() == 1
    said = capsys.readouterr()
    text = said.out + said.err + "".join((ws.out / n).read_text(encoding="utf-8") for n in ("run.log", "run.json"))
    for secret in ("SECRET", "ひみつ商店", "987"):
        assert secret not in text

"""マイナスの行(納品の返品・請求の赤伝)を差し引く設定 returns = "net"。書かなければ今までどおり除外する。

納品側のテストは Claude Sonnet 5.5 が改造の試しで書いたものを元にしている(docs/process-log.md)。
"""

import shutil

import pytest
from conftest import SAMPLE, delivery, invoice, order


def on(ws, value="net"):
    ws.edit_config('rounding = "floor"', f'rounding = "floor"\nreturns = "{value}"')


def base(ws, d_rows, i_rows, o_rows=None):
    """PO-1/A を対象に、PO-9/Z(一致する別の組み合わせ)を添える。"""
    ws.orders(*(o_rows or [order()]), order("PO-9", "Z"))
    ws.deliveries(*d_rows, delivery("D-9", "PO-9", "Z"))
    ws.invoices(*i_rows, invoice("INV-9", "PO-9", "Z"))


def row(ws):
    return ws.result()[("PO-1", "A")]


def test_setting_absent_keeps_returns_excluded(ws):
    base(ws, [delivery("D-1", qty="10"), delivery("D-2", qty="-2")], [invoice(qty="8", amount="800")])
    assert ws.run() == 1
    assert row(ws)["判定"] == "確認不能"
    assert {r["理由の種類"] for r in ws.read("rejected.csv")} == {"返品・値引き"}


def test_explicit_exclude_is_same_as_absent(ws):
    on(ws, "exclude")
    base(ws, [delivery("D-1", qty="10"), delivery("D-2", qty="-2")], [invoice(qty="8", amount="800")])
    assert ws.run() == 1
    assert row(ws)["判定"] == "確認不能"


def test_return_is_subtracted_and_match_is_shown_with_a_note(ws):
    on(ws)
    base(ws, [delivery("D-1", qty="10"), delivery("D-2", qty="-2")], [invoice(qty="8", amount="800")],
         [order(qty="8")])
    assert ws.run() == 0
    r = row(ws)
    assert (r["判定"], r["納品数量"], r["請求数量"], r["差額"]) == ("一致", "8", "8", "0")
    assert "返品 2" in r["説明"]
    assert ws.read("rejected.csv") == []


def test_invoice_that_ignores_the_return_is_not_a_match(ws):
    on(ws)
    base(ws, [delivery("D-1", qty="10"), delivery("D-2", qty="-2")], [invoice(qty="10", amount="1000")],
         [order(qty="10")])
    assert ws.run() == 1
    r = row(ws)
    assert r["判定"] == "差異あり"
    assert "過請求" in r["差異"] and "一部納品" in r["差異"]
    assert (r["納品数量"], r["あるべき金額"], r["差額"]) == ("8", "800", "200")


def test_return_larger_than_deliveries_is_never_a_match(ws):
    on(ws)
    base(ws, [delivery("D-1", qty="3"), delivery("D-2", qty="-5")], [invoice(qty="3", amount="300")])
    assert ws.run() == 1
    r = row(ws)
    assert r["判定"] == "確認不能"
    assert (r["あるべき金額"], r["差額"], r["差異"]) == ("", "", "")
    assert "返品" in r["説明"]


def test_full_return_is_unknown_not_waiting(ws):
    on(ws)
    base(ws, [delivery("D-1", qty="10"), delivery("D-2", qty="-10")], [invoice(qty="10", amount="1000")])
    assert ws.run() == 1
    assert row(ws)["判定"] == "確認不能"


def test_return_without_any_delivery_is_unknown(ws):
    on(ws)
    base(ws, [delivery("D-2", qty="-2")], [invoice(qty="10", amount="1000")])
    assert ws.run() == 1
    assert row(ws)["判定"] == "確認不能"


def test_return_for_unordered_item_is_unknown(ws):
    on(ws)
    base(ws, [delivery("D-1"), delivery("D-2", "PO-404", "X", "-1")], [invoice()])
    assert ws.run() == 1
    assert ws.result()[("PO-404", "X")]["判定"] == "確認不能"


def test_malformed_negative_invoice_row_stays_excluded(ws):
    # 金額だけがマイナス。赤伝なのか値引きなのか決められない
    on(ws)
    base(ws, [delivery("D-1", qty="10")], [invoice(qty="10", amount="1000"), invoice("INV-2", qty="1", price="100", amount="-100")])
    assert ws.run() == 1
    assert row(ws)["判定"] == "確認不能"
    assert [(r["種類"], r["理由の種類"]) for r in ws.read("rejected.csv")] == [("請求", "返品・値引き")]


def test_credit_note_is_netted_against_the_invoice(ws):
    # 10届いて2返品。請求10のあと赤伝2が届き、差し引き8で合う
    on(ws)
    base(ws, [delivery("D-1", qty="10"), delivery("D-2", qty="-2")],
         [invoice(qty="10", amount="1000"), invoice("INV-2", qty="-2", amount="-200")], [order(qty="8")])
    assert ws.run() == 0
    r = row(ws)
    assert (r["判定"], r["納品数量"], r["請求数量"], r["請求金額"], r["あるべき金額"], r["差額"]) == ("一致", "8", "8", "800", "800", "0")
    assert "返品 2" in r["説明"] and "赤伝 2" in r["説明"]


def test_credit_note_without_setting_is_excluded(ws):
    base(ws, [delivery("D-1", qty="10")], [invoice(qty="10", amount="1000"), invoice("INV-2", qty="-2", amount="-200")])
    assert ws.run() == 1
    assert row(ws)["判定"] == "確認不能"


def test_credit_note_larger_than_invoice_is_unknown(ws):
    on(ws)
    base(ws, [delivery("D-1", qty="10")], [invoice("INV-2", qty="-2", amount="-200")])
    assert ws.run() == 1
    r = row(ws)
    assert r["判定"] == "確認不能" and r["差額"] == ""
    assert "赤伝 2" in r["説明"]


def test_credit_note_rounds_to_cancel_the_original_line(ws):
    # 125 × 98.5 = 12312.5。切り捨てで 12312。赤伝は −12312 で打ち消す(−12313 ではない)
    on(ws)
    base(ws, [delivery("D-1", qty="125"), delivery("D-2", qty="-125"), delivery("D-3", qty="125")],
         [invoice(qty="125", price="98.5", amount="12312"), invoice("INV-2", qty="-125", price="98.5", amount="-12312"),
          invoice("INV-3", qty="125", price="98.5", amount="12312")],
         [order(qty="125", price="98.5")])
    assert ws.run() == 0
    assert row(ws)["判定"] == "一致"


def test_negative_order_row_stays_excluded(ws):
    on(ws)
    base(ws, [delivery()], [invoice()], [order(qty="-10")])
    assert ws.run() == 1
    assert row(ws)["判定"] == "確認不能"
    assert [(r["種類"], r["理由の種類"]) for r in ws.read("rejected.csv")] == [("発注", "返品・値引き")]


def test_zero_quantity_delivery_stays_excluded(ws):
    on(ws)
    base(ws, [delivery("D-1"), delivery("D-2", qty="0")], [invoice()])
    assert ws.run() == 1
    assert row(ws)["判定"] == "確認不能"
    assert {r["理由の種類"] for r in ws.read("rejected.csv")} == {"数量不正"}


def test_unreadable_return_quantity_is_not_guessed(ws):
    on(ws)
    base(ws, [delivery("D-1"), delivery("D-2", qty="マイナス2")], [invoice()])
    assert ws.run() == 1
    assert row(ws)["判定"] == "確認不能"


def test_invalid_setting_value_stops_with_code_2(ws, capsys):
    on(ws, "yes")
    base(ws, [delivery()], [invoice()])
    assert ws.run() == 2
    assert "[rules] returns" in capsys.readouterr().err
    assert not (ws.root / "out").exists()


def test_inputs_are_not_modified_with_returns_on(ws):
    on(ws)
    base(ws, [delivery("D-1", qty="10"), delivery("D-2", qty="-2")], [invoice(qty="8", amount="800")],
         [order(qty="8")])
    before = ws.input_hashes()
    ws.run()
    assert ws.input_hashes() == before

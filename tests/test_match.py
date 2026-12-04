"""照合と判定。受入条件 B1, B3, B4, B8。"""

import pytest
from conftest import delivery, invoice, order


def judge(ws):
    row = ws.one()
    return row["判定"], row["差異"]


def test_b1_all_three_agree(ws):
    ws.orders(order())
    ws.deliveries(delivery())
    ws.invoices(invoice())
    assert ws.run() == 0
    row = ws.one()
    assert (row["判定"], row["差異"], row["差額"], row["あるべき金額"]) == ("一致", "", "0", "1000")


def test_b1_split_deliveries_and_split_invoices_are_summed(ws):
    ws.orders(order(qty="10"))
    ws.deliveries(delivery("D-1", qty="4"), delivery("D-2", qty="6"))
    ws.invoices(invoice("INV-1", qty="4", amount="400"), invoice("INV-2", qty="6", amount="600"))
    assert ws.run() == 0
    row = ws.one()
    assert (row["判定"], row["納品数量"], row["請求数量"], row["請求金額"]) == ("一致", "10", "10", "1000")


def test_b1_files_in_any_order_and_format_give_same_result(ws):
    ws.orders(order("PO-1", "A"), name="b.csv")
    ws.orders(order("PO-2", "B"), name="a.csv")
    ws.csv("deliveries", "sjis.csv", [["D-1", "PO-1", "A", "10"]], ["納品書番号", "発注No", "品番", "検品数"], encoding="cp932")
    ws.deliveries(delivery("D-2", "PO-2", "B"))
    ws.invoices(invoice("INV-1", "PO-1", "A"), invoice("INV-1", "PO-2", "B"))
    assert ws.run() == 0
    assert [r["判定"] for r in ws.read("match_result.csv")] == ["一致", "一致"]


def test_codes_match_across_full_and_half_width(ws):
    ws.orders(order("PO-1", "A-1"))
    ws.deliveries(delivery(no="ＰＯ－１", item=" A-1 "))
    ws.invoices(invoice(no="PO-1", item="Ａ－１"))
    assert ws.run() == 0
    assert ws.one()["判定"] == "一致"


@pytest.mark.parametrize(
    "d_qty, inv, verdict, cats, diff",
    [
        ("10", invoice(qty="12", amount="1200"), "差異あり", "過請求", "200"),
        ("10", None, "差異あり", "未請求", "-1000"),
        ("10", invoice(qty="6", amount="600"), "差異あり", "一部未請求", "-400"),
        ("10", invoice(price="110", amount="1100"), "差異あり", "単価差", "100"),
        ("10", invoice(amount="1001"), "差異あり", "金額差", "1"),
        ("12", invoice(qty="12", amount="1200"), "差異あり", "過納", "0"),
        ("10", invoice(supplier="べつの商事"), "差異あり", "仕入先不一致", "0"),
        (None, invoice(), "差異あり", "未納・過請求", "1000"),
    ],
)
def test_b3_each_difference_is_named(ws, d_qty, inv, verdict, cats, diff):
    ws.orders(order())
    # 納品・請求が無い場合も、フォルダは空にできないので別の発注の行を置く
    ws.orders(order("PO-9", "Z"), name="other.csv")
    ws.deliveries(*([delivery(qty=d_qty)] if d_qty else []), delivery("D-9", "PO-9", "Z"))
    ws.invoices(*([inv] if inv else []), invoice("INV-9", "PO-9", "Z"))
    assert ws.run() == 1
    row = ws.result()[("PO-1", "A")]
    assert (row["判定"], row["差異"], row["差額"]) == (verdict, cats, diff)
    assert row["説明"]
    assert ws.result()[("PO-9", "Z")]["判定"] == "一致"


def test_b3_delivery_or_invoice_without_order(ws):
    ws.orders(order())
    ws.deliveries(delivery(), delivery("D-2", "PO-404", "X"))
    ws.invoices(invoice(), invoice("INV-2", "PO-405", "Y"))
    assert ws.run() == 1
    res = ws.result()
    for key in (("PO-404", "X"), ("PO-405", "Y")):
        assert (res[key]["判定"], res[key]["差異"], res[key]["発注数量"], res[key]["差額"]) == ("差異あり", "発注なし", "", "")


def test_b4_waiting_is_not_mixed_with_differences(ws):
    ws.orders(order("PO-1", "A"), order("PO-2", "B"), order("PO-3", "C"))
    ws.deliveries(delivery("D-1", "PO-2", "B", "4"), delivery("D-2", "PO-3", "C"))
    ws.invoices(invoice("INV-1", "PO-2", "B", "4", amount="400"), invoice("INV-1", "PO-3", "C"))
    # 届いていないだけなら、人が急いで見る必要はないので終了コードは 0
    assert ws.run() == 0
    res = ws.result()
    assert (res[("PO-1", "A")]["判定"], res[("PO-1", "A")]["差異"]) == ("納品待ち", "未納")
    assert (res[("PO-2", "B")]["判定"], res[("PO-2", "B")]["差異"]) == ("納品待ち", "一部納品")
    assert res[("PO-3", "C")]["判定"] == "一致"


@pytest.mark.parametrize("rounding, amount_ok", [("floor", "1231"), ("half_up", "1231"), ("ceil", "1232")])
def test_b8_rounding_rule_changes_the_verdict(ws, rounding, amount_ok):
    ws.edit_config('rounding = "floor"', f'rounding = "{rounding}"')
    ws.orders(order(qty="125", price="9.85"))  # 125 × 9.85 = 1231.25
    ws.deliveries(delivery(qty="125"))
    ws.invoices(invoice(qty="125", price="9.85", amount=amount_ok))
    assert ws.run() == 0
    assert ws.one()["判定"] == "一致"

    # 125 × 9.85 = 1231.25。切り捨てと四捨五入は 1231、切り上げは 1232
    other = "1232" if amount_ok == "1231" else "1231"
    ws.invoices(invoice(qty="125", price="9.85", amount=other))
    assert ws.run() == 1
    assert ws.one()["差異"] == "金額差"


def test_b8_half_up_rounds_a_half_upward(ws):
    ws.edit_config('rounding = "floor"', 'rounding = "half_up"')
    ws.orders(order(qty="125", price="98.5"))  # 12312.5 → 四捨五入なら 12313(切り捨てなら 12312)
    ws.deliveries(delivery(qty="125"))
    ws.invoices(invoice(qty="125", price="98.5", amount="12313"))
    assert ws.run() == 0


def test_rounding_gap_between_lines_and_total_is_reported(ws):
    # 1行ずつ切り捨てると 1+1=2、合計してから切り捨てると 3。数量も単価も合っているが 1円ずれる
    ws.orders(order(qty="2", price="1.5"))
    ws.deliveries(delivery("D-1", qty="1"), delivery("D-2", qty="1"))
    ws.invoices(invoice("INV-1", qty="1", price="1.5", amount="1"), invoice("INV-2", qty="1", price="1.5", amount="1"))
    assert ws.run() == 1
    row = ws.one()
    assert (row["判定"], row["差異"], row["差額"]) == ("差異あり", "端数差", "-1")


def test_dry_run_writes_nothing(ws):
    ws.orders(order())
    ws.deliveries(delivery())
    ws.invoices(invoice())
    assert ws.run("--dry-run") == 0
    assert not (ws.root / "out").exists()

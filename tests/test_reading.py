"""AI が請求書から読み取った表を、請求書に書いてある行数・小計・合計で検算する(src/three_way_match/reading.py)。"""

import csv

from conftest import delivery, invoice, order

TOTALS_HEADER = ["読み取りファイル", "元の請求書", "明細行数", "税抜小計", "消費税", "税込合計"]


def totals(ws, *rows, header=TOTALS_HEADER):
    with (ws.input / "invoice_totals.csv").open("w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        w.writerow(header)
        w.writerows(rows)


def two_lines(ws, second_amount="500", name="read_a.csv"):
    """請求書1通(2行、小計1,500、税150、合計1,650)を読み取った、という場面。"""
    ws.orders(order(), order("PO-2", "B", qty="5"))
    ws.deliveries(delivery(), delivery("D-2", "PO-2", "B", qty="5"))
    ws.invoices(invoice(), invoice("INV-1", "PO-2", "B", qty="5", amount=second_amount), name=name)


def verdicts(ws):
    return {r["判定"] for r in ws.read("match_result.csv")}


def test_reading_that_agrees_with_the_invoice_is_used(ws, capsys):
    two_lines(ws)
    totals(ws, ["read_a.csv", "a.pdf", "2", "1,500", "150", "1650"])
    assert ws.run() == 0
    assert verdicts(ws) == {"一致"}
    assert "読み取りの検算: 1件" in capsys.readouterr().out


def test_misread_amount_never_reaches_a_verdict(ws):
    # 500 を 580 と読み違えた。行の中では 5 × 100 ≠ 580 だが、単価も読み違えていれば行の検算は通ってしまう
    two_lines(ws, second_amount="580")
    totals(ws, ["read_a.csv", "a.pdf", "2", "1500", "150", "1650"])
    assert ws.run() == 1
    assert verdicts(ws) == {"確認不能"}
    rej = ws.read("rejected.csv")
    assert [(r["理由の種類"], r["出所ファイル"]) for r in rej] == [("読み取り不一致", "invoices/read_a.csv")]
    assert "1580" in rej[0]["理由"] and "1500" in rej[0]["理由"]


def test_dropped_line_is_caught_by_the_line_count(ws):
    ws.orders(order(), order("PO-2", "B", qty="5"))
    ws.deliveries(delivery(), delivery("D-2", "PO-2", "B", qty="5"))
    ws.invoices(invoice(), name="read_a.csv")  # 2行目を読み落とした
    totals(ws, ["read_a.csv", "a.pdf", "2", "1500", "150", "1650"])
    assert ws.run() == 1
    # 読み落とした行は「未請求」に見えてしまう。それを差異として出さない
    assert verdicts(ws) == {"確認不能"}
    assert "明細行数 2" in ws.read("rejected.csv")[0]["理由"]


def test_totals_that_do_not_add_up_are_rejected(ws):
    two_lines(ws)
    totals(ws, ["read_a.csv", "a.pdf", "2", "1500", "150", "1660"])
    assert ws.run() == 1
    assert verdicts(ws) == {"確認不能"}
    assert "税込合計 1660" in ws.read("rejected.csv")[0]["理由"]


def test_reading_without_totals_is_not_used(ws):
    # 検算を飛ばす抜け道にしない
    two_lines(ws)
    assert ws.run() == 1
    assert verdicts(ws) == {"確認不能"}
    assert "控え" in ws.read("rejected.csv")[0]["理由"]


def test_totals_entry_without_a_reading_is_reported(ws):
    two_lines(ws)
    totals(ws, ["read_a.csv", "a.pdf", "2", "1500", "150", "1650"], ["read_b.csv", "b.png", "3", "900", "90", "990"])
    assert ws.run() == 1
    assert verdicts(ws) == {"確認不能"}
    assert [r["出所ファイル"] for r in ws.read("rejected.csv")] == ["invoices/read_b.csv"]


def test_discount_line_counts_toward_the_subtotal(ws, capsys):
    # 発注番号の無い「値引き」行は照合には入らないが、請求書の小計には入っている
    ws.orders(order())
    ws.deliveries(delivery())
    ws.invoices(invoice(), ["INV-1", "", "", "サンプル商事", "", "", "-100"], name="read_a.csv")
    totals(ws, ["read_a.csv", "a.pdf", "2", "900", "90", "990"])
    assert ws.run() == 1
    assert verdicts(ws) == {"一致"}
    assert "読めない行を 1行" in capsys.readouterr().out


def test_blank_amount_in_a_reading_is_not_treated_as_zero(ws):
    ws.orders(order())
    ws.deliveries(delivery())
    ws.invoices(invoice(amount=""), name="read_a.csv")
    totals(ws, ["read_a.csv", "a.pdf", "1", "0", "0", "0"])
    assert ws.run() == 1
    assert verdicts(ws) == {"確認不能"}


def test_files_received_as_data_need_no_totals(ws):
    # CSV や Excel で届いた明細(read_ で始まらない)は、今までどおり
    two_lines(ws, name="seikyu.csv")
    assert ws.run() == 0


def test_received_file_listed_in_totals_is_checked_too(ws):
    two_lines(ws, second_amount="580", name="seikyu.csv")
    totals(ws, ["seikyu.csv", "", "2", "1500", "150", "1650"])
    assert ws.run() == 1
    assert verdicts(ws) == {"確認不能"}


def test_broken_totals_file_stops_before_matching(ws, capsys):
    two_lines(ws)
    totals(ws, ["read_a.csv", "a.pdf", "2", "", "150", "1650"])
    assert ws.run() == 2
    assert "数字を読めません" in capsys.readouterr().err
    assert not ws.out.exists()


def test_totals_file_with_wrong_headings_stops(ws, capsys):
    two_lines(ws)
    totals(ws, ["read_a.csv", "2"], header=["ファイル", "行数"])
    assert ws.run() == 2
    assert "見出し" in capsys.readouterr().err


def test_totals_file_is_not_modified(ws):
    two_lines(ws)
    totals(ws, ["read_a.csv", "a.pdf", "2", "1500", "150", "1650"])
    before = ws.input_hashes()
    ws.run()
    assert ws.input_hashes() == before and "invoice_totals.csv" in before

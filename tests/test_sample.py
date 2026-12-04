"""同梱サンプルを実行し、手計算の期待値(sample-data/expected)と突き合わせる。受入条件 B2。"""

import csv
import shutil

from conftest import SAMPLE
from openpyxl import load_workbook

COLUMNS = ["発注番号", "商品コード", "発注数量", "納品数量", "請求数量", "請求金額", "あるべき金額", "差額", "判定", "差異"]


def test_sample_matches_hand_calculated_result(ws):
    ws.use_sample()
    before = ws.input_hashes()

    assert ws.run() == 1  # 差異と除外があるので 1

    with (SAMPLE / "expected" / "match_result.csv").open(encoding="utf-8", newline="") as f:
        expected = list(csv.DictReader(f))
    actual = [{c: r[c] for c in COLUMNS} for r in ws.read("match_result.csv")]
    assert actual == expected

    rejected = {(r["種類"], r["出所ファイル"], r["行番号"], r["理由の種類"]) for r in ws.read("rejected.csv")}
    assert rejected == {
        ("請求", "invoices/read_gazai.csv", "3", "重複"),
        ("請求", "invoices/read_gazai.csv", "4", "重複"),
        ("請求", "invoices/read_hikki.csv", "4", "必須欠落"),  # 発注番号の無い「お値引き」の行
    }

    wb = load_workbook(ws.out / "differences.xlsx")
    assert wb.sheetnames == ["要確認", "納品待ち", "集計", "仕入先別", "全件"]
    assert wb["要確認"].max_row == 1 + 7  # 差異あり 6 + 確認不能 1
    assert wb["納品待ち"].max_row == 1 + 1
    assert wb["全件"].max_row == 1 + 11
    summary = {r[0]: r[1] for r in wb["集計"].iter_rows(values_only=True) if r[0]}
    assert (summary["一致"], summary["納品待ち"], summary["差異あり"], summary["確認不能"]) == (3, 1, 6, 1)
    assert summary["差額の合計(差異ありのみ)"] == -21099
    # 仕入先, 組み合わせ, 一致, 納品待ち, 差異あり, 確認不能, 請求金額の合計, 差額の合計(手計算は expected/README.md)
    assert [list(r) for r in wb["仕入先別"].iter_rows(min_row=2, values_only=True)] == [
        ["サンプル画材", 3, 1, 0, 1, 1, 22500, -24000],
        ["サンプル筆記具", 3, 0, 1, 2, 0, 33500, 2300],
        ["サンプル紙業", 4, 2, 0, 2, 0, 61513, 601],
        ["(仕入先の記載なし)", 1, 0, 0, 1, 0, 0, 0],
    ]
    assert ws.input_hashes() == before


def _misread(ws, name, old, new):
    path = ws.input / "invoices" / name
    text = path.read_text(encoding="utf-8-sig")
    assert text.count(old) == 1
    path.write_text(text.replace(old, new), encoding="utf-8-sig")


def test_one_misread_digit_stops_every_verdict(ws):
    """AI が金額を1桁読み違えたら、その請求書は照合に入らず、どの組み合わせも一致と出ない。"""
    ws.use_sample()
    _misread(ws, "read_shigyo.csv", "12313", "12318")  # 3 を 8 と読んだ

    assert ws.run() == 1
    # 欠けた請求書の行がどの組み合わせのものか、道具には分からない。1通でも合わなければ全件を人に返す
    assert {r["判定"] for r in ws.result().values()} == {"確認不能"}
    assert [(r["出所ファイル"], r["理由の種類"]) for r in ws.read("rejected.csv") if r["理由の種類"] == "読み取り不一致"] == [
        ("invoices/read_shigyo.csv", "読み取り不一致")
    ]


def test_a_dropped_line_is_caught_by_the_line_count(ws):
    """明細を1行読み落としても止まる。合計だけでは、行の落ちと金額の読み違いを区別できない。"""
    ws.use_sample()
    path = ws.input / "invoices" / "read_shigyo.csv"
    lines = path.read_text(encoding="utf-8-sig").splitlines(keepends=True)
    path.write_text("".join(lines[:-1]), encoding="utf-8-sig")

    assert ws.run() == 1
    assert any(r["理由の種類"] == "読み取り不一致" for r in ws.read("rejected.csv"))
    assert ws.result()[("PO-1101", "N-A5")]["判定"] == "確認不能"

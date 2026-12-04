"""除外・確認不能・原本不変・再実行・書き出し。受入条件 B5〜B7, B9〜B13。"""

import shutil

import pytest
from conftest import SAMPLE, delivery, invoice, order
from openpyxl import Workbook, load_workbook


def base(ws):
    ws.orders(order("PO-1", "A"), order("PO-2", "B"))
    ws.deliveries(delivery("D-1", "PO-1", "A"), delivery("D-1", "PO-2", "B"))
    ws.invoices(invoice("INV-1", "PO-1", "A"), invoice("INV-1", "PO-2", "B"))


def test_b5_duplicate_invoice_lines_are_never_adopted(ws):
    ws.orders(order("PO-1", "A"), order("PO-2", "B"))
    ws.deliveries(delivery("D-1", "PO-1", "A"), delivery("D-1", "PO-2", "B"))
    ws.invoices(invoice("INV-1", "PO-1", "A"), invoice("INV-1", "PO-1", "A"), invoice("INV-1", "PO-2", "B"))
    assert ws.run() == 1
    res = ws.result()
    row = res[("PO-1", "A")]
    assert (row["判定"], row["差異"], row["差額"], row["あるべき金額"]) == ("確認不能", "", "", "")
    assert "除外された行" in row["説明"]
    assert res[("PO-2", "B")]["判定"] == "一致"
    rejected = ws.read("rejected.csv")
    assert [(r["種類"], r["行番号"], r["理由の種類"]) for r in rejected] == [("請求", "2", "重複"), ("請求", "3", "重複")]
    assert "二重請求" in rejected[0]["理由"]


def test_b5_duplicate_orders_and_deliveries(ws):
    ws.orders(order("PO-1", "A"), order("PO-1", "A", qty="20"), order("PO-2", "B"), order("PO-3", "C"))
    ws.deliveries(delivery("D-1", "PO-1", "A"), delivery("D-1", "PO-2", "B"), delivery("D-1", "PO-2", "B"), delivery("D-1", "PO-3", "C"))
    ws.invoices(invoice("INV-1", "PO-1", "A"), invoice("INV-1", "PO-2", "B"), invoice("INV-1", "PO-3", "C"))
    assert ws.run() == 1
    res = ws.result()
    # 発注が重複した組み合わせを「発注なし」と言わない。分からない、と言う
    assert (res[("PO-1", "A")]["判定"], res[("PO-1", "A")]["差異"]) == ("確認不能", "")
    assert res[("PO-2", "B")]["判定"] == "確認不能"
    assert res[("PO-3", "C")]["判定"] == "一致"


def test_same_item_on_different_delivery_notes_is_not_a_duplicate(ws):
    ws.orders(order(qty="10"))
    ws.deliveries(delivery("D-1", qty="5"), delivery("D-2", qty="5"))
    ws.invoices(invoice())
    assert ws.run() == 0


@pytest.mark.parametrize(
    "bad, category",
    [
        (invoice("INV-2", "PO-1", "A", qty="-2", amount="-200"), "返品・値引き"),
        (invoice("INV-2", "PO-1", "A", qty="1", price="100", amount="-100"), "返品・値引き"),
        (invoice("INV-2", "PO-1", "A", qty="0", amount="0"), "数量不正"),
        (invoice("INV-2", "PO-1", "A", qty="未定"), "数量不正"),
        (invoice("INV-2", "PO-1", "A", amount="千円"), "金額不正"),
        (invoice("INV-2", "PO-1", "A", price=""), "必須欠落"),
    ],
)
def test_b6_bad_rows_are_excluded_and_key_becomes_unknown(ws, bad, category):
    ws.orders(order("PO-1", "A"), order("PO-2", "B"))
    ws.deliveries(delivery("D-1", "PO-1", "A"), delivery("D-1", "PO-2", "B"))
    ws.invoices(invoice("INV-1", "PO-1", "A"), invoice("INV-1", "PO-2", "B"), bad)
    assert ws.run() == 1
    res = ws.result()
    # 残りの行だけ見れば数字は合っている。それでも「一致」とは言わない
    assert res[("PO-1", "A")]["判定"] == "確認不能"
    assert res[("PO-2", "B")]["判定"] == "一致"
    assert [r["理由の種類"] for r in ws.read("rejected.csv")] == [category]


def test_b6_row_without_readable_key_still_fails_the_run(ws, capsys):
    base(ws)
    ws.invoices(invoice("INV-1", "PO-1", "A"), invoice("INV-1", "PO-2", "B"), invoice("INV-1", "", "A"))
    assert ws.run() == 1
    assert [r["理由の種類"] for r in ws.read("rejected.csv")] == ["必須欠落"]
    # どの組み合わせの行か分からないので確認不能にはできない。その代わり、必ず人に知らせる
    assert "読めない行を 1行" in capsys.readouterr().out
    assert "読めない行を 1行" in (ws.out / "run.log").read_text(encoding="utf-8")


def test_unreadable_file_is_named_on_screen_even_in_dry_run(ws, capsys):
    base(ws)
    ws.csv("invoices", "broken.csv", [["x", "y"]], ["なにか", "別の表"])
    assert ws.run("--dry-run") == 1
    out = capsys.readouterr().out
    assert "読めなかったファイル: invoices/broken.csv" in out
    assert "必須の列が見つかりません" in out


def test_b7_unreadable_file_makes_everything_unknown(ws):
    base(ws)
    ws.csv("invoices", "broken.csv", [["x", "y"]], ["なにか", "別の表"])
    (ws.input / "invoices" / "fake.xlsx").write_text("これはExcelではありません", encoding="utf-8")
    (ws.input / "invoices" / "empty.csv").write_bytes(b"")
    (ws.input / "invoices" / "memo.txt").write_text("対象外", encoding="utf-8")
    assert ws.run() == 1
    rows = ws.read("match_result.csv")
    assert {r["判定"] for r in rows} == {"確認不能"}
    assert all("読めなかった請求のファイル" in r["説明"] for r in rows)
    rejected = ws.read("rejected.csv")
    assert {(r["出所ファイル"], r["理由の種類"]) for r in rejected} == {
        ("invoices/broken.csv", "ファイル除外"),
        ("invoices/fake.xlsx", "ファイル除外"),
        ("invoices/empty.csv", "ファイル除外"),
    }
    assert "必須の列が見つかりません" in next(r["理由"] for r in rejected if r["出所ファイル"] == "invoices/broken.csv")
    assert "memo.txt" in (ws.out / "run.log").read_text(encoding="utf-8")


def test_b7_oversized_file_is_excluded(ws):
    base(ws)
    ws.edit_config("max_file_mb = 20", "max_file_mb = 0.0001")
    assert ws.run() == 1
    assert {r["理由の種類"] for r in ws.read("rejected.csv")} == {"ファイル除外"}


def test_b8_missing_rounding_rule_stops_with_code_2(ws, capsys):
    base(ws)
    ws.edit_config('rounding = "floor"', "")
    assert ws.run() == 2
    assert "端数" in capsys.readouterr().err
    assert not (ws.root / "out").exists()


def test_b9_inputs_are_not_modified(ws):
    shutil.copytree(SAMPLE / "input", ws.input, dirs_exist_ok=True)
    before = ws.input_hashes()
    ws.run()
    assert ws.input_hashes() == before


def test_b10_rerun_gives_identical_output(ws):
    shutil.copytree(SAMPLE / "input", ws.input, dirs_exist_ok=True)
    ws.run()
    first = {n: (ws.out / n).read_bytes() for n in ("match_result.csv", "rejected.csv", "run.json")}
    cells = [[c.value for c in row] for s in load_workbook(ws.out / "differences.xlsx") for row in s.iter_rows()]
    ws.run()
    assert first == {n: (ws.out / n).read_bytes() for n in first}
    assert cells == [[c.value for c in row] for s in load_workbook(ws.out / "differences.xlsx") for row in s.iter_rows()]
    assert sorted(p.name for p in (ws.root / "out").iterdir()) == ["2026-11"]


def test_b11_formula_like_text_is_not_executed(ws):
    evil = '=HYPERLINK("http://example.invalid","x")'
    ws.orders(order("PO-1", "A", name=evil, supplier="@SUM(1)"), order("+PO-2", "-B"))
    ws.deliveries(delivery("D-1", "PO-1", "A"), delivery("D-1", "+PO-2", "-B"))
    ws.invoices(invoice("INV-1", "PO-1", "A", supplier="@SUM(1)"), invoice("INV-1", "+PO-2", "-B"), invoice("=1+1", "PO-1", "A", qty="x"))
    ws.run()
    for name in ("match_result.csv", "rejected.csv"):
        text = (ws.out / name).read_text(encoding="utf-8-sig")
        for line in text.splitlines()[1:]:
            for cell in next(__import__("csv").reader([line])):
                assert not cell.startswith(("=", "+", "@")), cell
    wb = load_workbook(ws.out / "differences.xlsx")
    for sheet in wb:
        for row in sheet.iter_rows():
            for c in row:
                assert c.data_type != "f", (sheet.title, c.coordinate, c.value)


def test_b12_failed_write_keeps_previous_result(ws, monkeypatch, capsys):
    base(ws)
    assert ws.run() == 0
    before = (ws.out / "match_result.csv").read_bytes()

    from three_way_match import writers

    def boom(*a, **k):
        raise OSError(28, "No space left on device")

    monkeypatch.setattr(writers, "_write_xlsx", boom)
    ws.invoices(invoice("INV-1", "PO-1", "A", amount="999"), invoice("INV-1", "PO-2", "B"))
    assert ws.run() == 2
    assert "書き出せません" in capsys.readouterr().err
    assert (ws.out / "match_result.csv").read_bytes() == before
    assert sorted(p.name for p in (ws.root / "out").iterdir()) == ["2026-11"]


def test_b12_input_changed_during_run_is_not_committed(ws, monkeypatch, capsys):
    base(ws)
    from three_way_match import writers

    real = writers._write_xlsx

    def touch_then_write(*a, **k):
        (ws.input / "orders" / "o.csv").write_text("書き換えられた", encoding="utf-8")
        return real(*a, **k)

    monkeypatch.setattr(writers, "_write_xlsx", touch_then_write)
    assert ws.run() == 2
    assert "変更されました" in capsys.readouterr().err
    assert not ws.out.exists()


@pytest.mark.parametrize("folder, label", [("orders", "発注"), ("deliveries", "納品"), ("invoices", "請求")])
def test_b13_missing_or_empty_folder_stops_with_code_2(ws, capsys, folder, label):
    base(ws)
    for p in (ws.input / folder).iterdir():
        p.unlink()
    assert ws.run() == 2
    assert label in capsys.readouterr().err
    shutil.rmtree(ws.input / folder)
    assert ws.run() == 2
    assert f"{label}のフォルダが見つかりません" in capsys.readouterr().err
    assert not (ws.root / "out").exists()


@pytest.mark.parametrize(
    "old, new, word",
    [
        ('period = "2026-11"', 'period = "../outside"', "期間"),
        ('rounding = "floor"', 'rounding = "bankers"', "端数"),
        ('folder = "invoices"', 'folder = "../invoices"', "folder"),
        ('folder = "invoices"', 'folder = "orders"', "別々のフォルダ"),
        ('qty = ["請求数量"]', 'kazu = ["請求数量"]', "kazu"),
        ('dir = "out" ', 'dir = "input/out" ', "入力フォルダの中"),
    ],
)
def test_bad_config_stops_with_code_2(ws, capsys, old, new, word):
    base(ws)
    ws.edit_config(old, new)
    assert ws.run() == 2
    assert word in capsys.readouterr().err


def test_folder_symlink_pointing_outside_is_refused(ws, tmp_path_factory, capsys):
    base(ws)
    outside = tmp_path_factory.mktemp("outside")
    shutil.rmtree(ws.input / "invoices")
    (ws.input / "invoices").symlink_to(outside, target_is_directory=True)
    assert ws.run() == 2
    assert "入力フォルダの中" in capsys.readouterr().err


def test_symlink_in_input_is_not_followed(ws, tmp_path_factory):
    base(ws)
    outside = tmp_path_factory.mktemp("outside") / "secret.csv"
    outside.write_text("請求番号,発注番号,商品コード,仕入先,数量,単価,金額\nINV-9,PO-1,A,x,99,100,9900\n", encoding="utf-8")
    (ws.input / "invoices" / "link.csv").symlink_to(outside)
    assert ws.run() == 0
    assert ws.result()[("PO-1", "A")]["請求数量"] == "10"


def test_xlsx_inputs_and_ambiguous_header(ws):
    ws.orders(order())
    ws.deliveries(delivery())
    wb = Workbook()
    sh = wb.active
    sh.append(["請求番号", "発注番号", "商品コード", "数量", "請求数量", "単価", "金額"])
    sh.append(["INV-1", "PO-1", "A", 10, 10, 100, 1000])
    wb.save(ws.input / "invoices" / "i.xlsx")
    assert ws.run() == 1
    assert "複数あります" in ws.read("rejected.csv")[0]["理由"]


def test_log_does_not_contain_values(ws):
    ws.orders(order(supplier="ひみつ商事", price="777"))
    ws.deliveries(delivery())
    ws.invoices(invoice(supplier="ひみつ商事", price="777", amount="7770"))
    ws.run()
    for name in ("run.log", "run.json"):
        text = (ws.out / name).read_text(encoding="utf-8")
        assert "ひみつ商事" not in text and "777" not in text

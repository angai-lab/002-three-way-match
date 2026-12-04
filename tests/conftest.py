import csv
import hashlib
import shutil
from pathlib import Path

import pytest

SAMPLE = Path(__file__).resolve().parent.parent / "sample-data"
ORDER_HEADER = ["発注番号", "商品コード", "商品名", "仕入先", "数量", "単価"]
DELIVERY_HEADER = ["納品番号", "発注番号", "商品コード", "数量"]
INVOICE_HEADER = ["請求番号", "発注番号", "商品コード", "仕入先", "数量", "単価", "金額"]


class Workspace:
    """テストごとの作業場。サンプルの設定をコピーし、入力は各テストが置く。"""

    def __init__(self, root: Path):
        self.root = root
        self.input = root / "input"
        for name in ("orders", "deliveries", "invoices"):
            (self.input / name).mkdir(parents=True)
        self.config = root / "config.toml"
        # サンプルは返品を差し引く設定で配っている。テストは既定(差し引かない)から始め、必要なものだけが有効にする
        text = (SAMPLE / "config.toml").read_text(encoding="utf-8")
        assert 'returns = "net"\n' in text
        self.config.write_text(text.replace('returns = "net"\n', ""), encoding="utf-8")

    def use_sample(self):
        """同梱サンプルを、配っている設定のまま使う。"""
        shutil.copy(SAMPLE / "config.toml", self.config)
        shutil.copytree(SAMPLE / "input", self.input, dirs_exist_ok=True)

    def csv(self, folder, name, rows, header, encoding="utf-8-sig"):
        path = self.input / folder / name
        with path.open("w", encoding=encoding, newline="") as f:
            w = csv.writer(f)
            if header:
                w.writerow(header)
            w.writerows(rows)
        return path

    def orders(self, *rows, name="o.csv"):
        return self.csv("orders", name, rows, ORDER_HEADER)

    def deliveries(self, *rows, name="d.csv"):
        return self.csv("deliveries", name, rows, DELIVERY_HEADER)

    def invoices(self, *rows, name="i.csv"):
        return self.csv("invoices", name, rows, INVOICE_HEADER)

    def edit_config(self, old, new):
        text = self.config.read_text(encoding="utf-8")
        assert old in text
        self.config.write_text(text.replace(old, new), encoding="utf-8")

    def run(self, *args):
        from three_way_match.cli import main

        return main(["--config", str(self.config), *args])

    @property
    def out(self):
        return self.root / "out" / "2026-11"

    def read(self, name):
        with (self.out / name).open(encoding="utf-8-sig", newline="") as f:
            return list(csv.DictReader(f))

    def result(self):
        """(発注番号, 商品コード) -> 行。"""
        return {(r["発注番号"], r["商品コード"]): r for r in self.read("match_result.csv")}

    def one(self):
        rows = self.read("match_result.csv")
        assert len(rows) == 1
        return rows[0]

    def input_hashes(self):
        return {
            str(p.relative_to(self.input)): hashlib.sha256(p.read_bytes()).hexdigest()
            for p in sorted(self.input.rglob("*")) if p.is_file()
        }


@pytest.fixture
def ws(tmp_path):
    return Workspace(tmp_path)


def order(no="PO-1", item="A", qty="10", price="100", name="品物", supplier="サンプル商事"):
    return [no, item, name, supplier, qty, price]


def delivery(dno="D-1", no="PO-1", item="A", qty="10"):
    return [dno, no, item, qty]


def invoice(ino="INV-1", no="PO-1", item="A", qty="10", price="100", amount="1000", supplier="サンプル商事"):
    return [ino, no, item, supplier, qty, price, amount]

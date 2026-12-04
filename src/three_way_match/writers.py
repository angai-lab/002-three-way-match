"""結果の書き出し。一時フォルダに全部書いてから、まとめて確定する。

確定の手順と数式注入対策は SOLUTION #001 の writers.py と同じ。違いは docs/reuse-notes.md。
"""

from __future__ import annotations

import csv
import json
import os
import shutil
from collections import Counter
from datetime import datetime
from decimal import Decimal
from pathlib import Path

from . import __version__
from .config import DOC_LABELS, DOCS, Config
from .intake import FatalError, Intake, sha256
from .match import DIFF, UNKNOWN, VERDICTS, WAITING, Line, Outcome, num

_FORMULA_START = ("=", "+", "-", "@", "\t", "\r")
RESULT_HEADER = [
    "発注番号", "商品コード", "商品名", "仕入先", "発注数量", "納品数量", "請求数量",
    "発注単価", "請求単価", "請求金額", "あるべき金額", "差額", "判定", "差異", "説明",
]


def safe_text(value: str) -> str:
    """表計算ソフトが数式として実行しないよう、危ない先頭文字の前に ' を置く。"""
    if value and value.startswith(_FORMULA_START):
        return "'" + value
    return value


def result_row(line: Line) -> list:
    """1行分の値。数は Decimal のまま返し、書き出す側が形式を決める。"""
    if len(line.invoice_prices) == 1:
        price = line.invoice_prices[0]
    else:
        price = "複数" if line.invoice_prices else None
    return [
        line.order_no, line.item_code, line.item_name, line.supplier,
        line.ordered, line.delivered, line.invoiced, line.order_price, price,
        line.invoice_amount, line.expected, line.diff,
        line.verdict, "・".join(line.categories), line.note,
    ]


def _csv_cell(value) -> str:
    if value is None:
        return ""
    if isinstance(value, Decimal):
        return num(value)
    return safe_text(str(value))


def _xl(value):
    if isinstance(value, Decimal):
        return int(value) if value == value.to_integral_value() else float(value)
    return value


def _write_csv(path: Path, header: list[str], rows) -> None:
    # utf-8-sig: BOM が無いと Excel が Shift_JIS と誤認して文字化けする
    with path.open("w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f, lineterminator="\r\n")
        w.writerow(header)
        w.writerows(rows)


def _write_xlsx(path: Path, outcome: Outcome, intake: Intake, cfg: Config) -> None:
    from openpyxl import Workbook
    from openpyxl.styles import Font

    wb = Workbook()
    review = wb.active
    review.title = "要確認"
    waiting = wb.create_sheet("納品待ち")
    summary = wb.create_sheet("集計")
    suppliers = wb.create_sheet("仕入先別")
    everything = wb.create_sheet("全件")

    for sheet, verdicts in ((review, (DIFF, UNKNOWN)), (waiting, (WAITING,)), (everything, None)):
        sheet.append(RESULT_HEADER)
        for line in outcome.lines:
            if verdicts is None or line.verdict in verdicts:
                sheet.append([_xl(v) for v in result_row(line)])

    summary.append(["判定", "件数"])
    for verdict, n in outcome.counts().items():
        summary.append([verdict, n])
    summary.append(["合計", len(outcome.lines)])
    summary.append([])
    summary.append(["差異の種類", "件数"])
    for cat, n in outcome.category_counts().items():
        summary.append([cat, n])
    summary.append([])
    summary.append(["差額の合計(差異ありのみ)", _xl(outcome.diff_total())])
    summary.append(["除外した行", sum(1 for r in intake.rejects if r.row is not None)])
    summary.append(["うち、どの組み合わせの行か分からないもの", intake.unplaced_rows])
    summary.append(["読めなかったファイル", sum(1 for f in intake.files if f.status == "除外")])
    summary.append(["端数処理", cfg.rounding_label])

    suppliers.append(["仕入先", "組み合わせ", *VERDICTS, "請求金額の合計", "差額の合計(差異ありのみ)"])
    for name, counts, amount, diff in outcome.by_supplier():
        suppliers.append([name, sum(counts.values()), *counts.values(), _xl(amount), _xl(diff)])

    for sheet in wb.worksheets:
        for c in sheet[1]:
            c.font = Font(bold=True)
        for row in sheet.iter_rows():
            for c in row:
                # openpyxl は "=" で始まる文字列を数式として保存するので、文字列型に戻す
                if isinstance(c.value, str) and c.data_type == "f":
                    c.data_type = "s"
    wb.save(path)


def build_run_info(outcome: Outcome, intake: Intake, cfg: Config) -> dict:
    return {
        "tool": "three-way-match",
        "version": __version__,
        "period": cfg.period,
        "rounding": cfg.rounding,
        "config": {"file": cfg.path.name, "sha256": sha256(cfg.path.read_bytes())},
        "inputs": [
            {
                "kind": f.doc,
                "file": f.name,
                "sha256": f.sha256,
                "bytes": f.size,
                "status": f.status,
                "rows": f.rows,
                "accepted": f.accepted,
            }
            for f in intake.files
        ],
        "ignored": intake.ignored,
        "counts": {
            "keys": len(outcome.lines),
            "verdicts": outcome.counts(),
            "categories": outcome.category_counts(),
            "rows_rejected": sum(1 for r in intake.rejects if r.row is not None),
            "rows_rejected_without_key": intake.unplaced_rows,
            "files_rejected": sum(1 for f in intake.files if f.status == "除外"),
        },
        "reject_reasons": dict(sorted(Counter(r.category for r in intake.rejects).items())),
    }


def format_log(outcome: Outcome, intake: Intake, cfg: Config, started: datetime, seconds: float) -> str:
    """人が読むための記録。金額や社名などの値は書かない(件数と理由の種類だけ)。"""
    info = build_run_info(outcome, intake, cfg)
    lines = [
        f"three-way-match {__version__}",
        f"実行日時: {started:%Y-%m-%d %H:%M:%S}  所要時間: {seconds:.2f}秒",
        f"期間: {cfg.period}  設定: {cfg.path.name}  端数処理: {cfg.rounding_label}",
        "",
        "入力ファイル:",
    ]
    for doc in DOCS:
        for f in (f for f in intake.files if f.doc == doc):
            line = f"  {DOC_LABELS[doc]}  {f.status}  {f.name}  {f.rows}行中 {f.accepted}行を採用"
            if f.reason:
                line += f"  理由: {f.reason}"
            lines.append(line)
    if intake.ignored:
        lines.append("対象外として読まなかったファイル: " + "、".join(intake.ignored))
    c = info["counts"]
    lines += ["", f"照合した組み合わせ: {c['keys']}件"]
    lines += [f"  {v}: {n}件" for v, n in c["verdicts"].items()]
    if c["categories"]:
        lines.append("差異の種類:")
        lines += [f"  {cat}: {n}件" for cat, n in c["categories"].items()]
    lines.append(f"除外した行: {c['rows_rejected']}行  読めなかったファイル: {c['files_rejected']}件")
    lines += [f"  {reason}: {n}件" for reason, n in info["reject_reasons"].items()]
    if intake.unplaced_rows:
        lines.append(
            f"注意: 発注番号か商品コードが読めない行を {intake.unplaced_rows}行 除外しました。"
            "「一致」と出た組み合わせに関係する行かもしれません。rejected.csv で確かめてください。"
        )
    return "\n".join(lines) + "\n"


def write_outputs(outcome: Outcome, intake: Intake, cfg: Config, started: datetime, seconds: float, before_commit=None) -> Path:
    """out/<期間>/ に結果を確定する。途中で失敗したら何も残さない。"""
    final = cfg.output_dir / cfg.period
    tmp = cfg.output_dir / f".tmp-{cfg.period}-{os.getpid()}"
    old = cfg.output_dir / f".old-{cfg.period}-{os.getpid()}"
    try:
        cfg.output_dir.mkdir(parents=True, exist_ok=True)
        if tmp.exists():
            shutil.rmtree(tmp)
        tmp.mkdir()
    except OSError as e:
        raise FatalError(f"出力先を作れません: {cfg.output_dir}({e.strerror})。書き込める場所を設定してください。") from None

    try:
        _write_csv(tmp / "match_result.csv", RESULT_HEADER, ([_csv_cell(v) for v in result_row(line)] for line in outcome.lines))
        _write_csv(
            tmp / "rejected.csv",
            ["種類", "出所ファイル", "行番号", "理由の種類", "理由", "発注番号", "商品コード", "数量", "単価", "金額"],
            (
                [DOC_LABELS[r.doc], safe_text(r.file), "" if r.row is None else r.row, r.category, safe_text(r.reason)]
                + [safe_text(r.raw.get(k, "")) for k in ("order_no", "item_code", "qty", "unit_price", "amount")]
                for r in intake.rejects
            ),
        )
        _write_xlsx(tmp / "differences.xlsx", outcome, intake, cfg)
        (tmp / "run.json").write_text(
            json.dumps(build_run_info(outcome, intake, cfg), ensure_ascii=False, indent=2) + "\n", encoding="utf-8"
        )
        (tmp / "run.log").write_text(format_log(outcome, intake, cfg, started, seconds), encoding="utf-8")
        if before_commit:
            before_commit()
        if final.exists():
            final.rename(old)
        try:
            tmp.rename(final)
        except OSError:
            if old.exists():
                old.rename(final)  # 前回の結果を元に戻す
            raise
        shutil.rmtree(old, ignore_errors=True)
    except OSError as e:
        shutil.rmtree(tmp, ignore_errors=True)
        raise FatalError(
            f"結果を書き出せませんでした({e.strerror or e})。出力先のファイルを Excel で開いていたら閉じてください。"
        ) from None
    except BaseException:
        shutil.rmtree(tmp, ignore_errors=True)
        raise
    return final

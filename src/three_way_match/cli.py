"""コマンドライン入口。終了コード: 0=すべて一致または納品待ち / 1=要確認あり(結果は出力済み) / 2=実行できず。"""

from __future__ import annotations

import argparse
import sys
import time
from datetime import datetime
from pathlib import Path

from . import __version__
from .config import ConfigError, load_config
from .intake import FatalError, load, verify_unchanged
from .match import match
from .writers import write_outputs


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        prog="three_way_match",
        description="発注・納品・請求の明細を突き合わせ、合わない行を一覧にします。原本は変更しません。",
    )
    parser.add_argument("--config", default="config.toml", help="設定ファイル(既定: config.toml)")
    parser.add_argument("--period", help="期間の名前(例: 2026-11)。出力フォルダ名になります。設定ファイルより優先します")
    parser.add_argument("--dry-run", action="store_true", help="読み込みと照合だけ行い、ファイルを書き出しません")
    parser.add_argument("--version", action="version", version=__version__)
    args = parser.parse_args(argv)

    started, t0 = datetime.now(), time.perf_counter()
    try:
        cfg = load_config(Path(args.config), args.period)
        intake = load(cfg)
        outcome = match(intake, cfg)
        seconds = time.perf_counter() - t0
        if args.dry_run:
            verify_unchanged(intake.hashes)
            out = None
        else:
            out = write_outputs(outcome, intake, cfg, started, seconds, before_commit=lambda: verify_unchanged(intake.hashes))
    except (ConfigError, FatalError) as e:
        print(f"エラー: {e}", file=sys.stderr)
        return 2

    rows_rejected = sum(1 for r in intake.rejects if r.row is not None)
    files_rejected = sum(1 for f in intake.files if f.status == "除外")
    print(f"期間 {cfg.period}: {len(intake.files)}ファイルを読み、{len(outcome.lines)}件の組み合わせを照合しました(端数処理: {cfg.rounding_label})。")
    print("  " + " / ".join(f"{v} {n}件" for v, n in outcome.counts().items()))
    for cat, n in outcome.category_counts().items():
        print(f"    {cat}: {n}件")
    if intake.reading_checked:
        print(f"  読み取りの検算: {intake.reading_checked}件の読み取りが、請求書の明細行数・小計・合計と合いました")
    if rows_rejected or files_rejected:
        print(f"  除外した行 {rows_rejected}行 / 読めなかったファイル {files_rejected}件")
        # 件数だけでは、どのファイルを直せばよいか分からない。run.log を探させずに、その場で名前と理由を見せる
        for f in intake.files:
            if f.status == "除外":
                print(f"    読めなかったファイル: {f.name}")
                print(f"      理由: {f.reason}")
    if intake.unplaced_rows:
        print(
            f"  注意: 発注番号か商品コードが読めない行を {intake.unplaced_rows}行 除外しました。"
            "「一致」と出た組み合わせに関係する行かもしれません。"
        )
    if out is None:
        print("(--dry-run のため、ファイルは書き出していません)")
    else:
        print(f"出力先: {out}")
    problems = outcome.needs_review or bool(intake.rejects)
    if problems and out is not None:
        print("人が確認する行は differences.xlsx の「要確認」に、除外した行とその理由は rejected.csv にあります。")
    return 1 if problems else 0

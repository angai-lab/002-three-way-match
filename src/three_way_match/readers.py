"""CSV / XLSX を「見出し行 + データ行」の形で読む。原本は読み取り専用で開く。"""

from __future__ import annotations

import csv
import io
import zipfile
from pathlib import Path

from .config import Config


class FileRejected(Exception):
    """そのファイルだけ取り込めない。他のファイルの処理は続ける。"""


def read_table(path: Path, data: bytes, cfg: Config) -> tuple[list, list[tuple[int, list]]]:
    """(見出し, [(行番号, 値のリスト), ...]) を返す。行番号は見出しを1行目とした番号。"""
    suffix = path.suffix.lower()
    if suffix == ".csv":
        rows = _read_csv(data, cfg)
    elif suffix == ".xlsx":
        rows = _read_xlsx(data, cfg)
    else:  # 呼び出し側で絞っているので通常は来ない
        raise FileRejected("対応していない形式です(.csv と .xlsx のみ)。")
    numbered = [(i, list(r)) for i, r in enumerate(rows, start=1)]
    while numbered and all(_empty(v) for v in numbered[0][1]):
        numbered.pop(0)
    if not numbered:
        raise FileRejected("中身が空です。見出し行もありません。")
    header = numbered[0][1]
    body = [(n, r) for n, r in numbered[1:] if not all(_empty(v) for v in r)]
    return header, body


def _empty(value) -> bool:
    return value is None or (isinstance(value, str) and value.strip() == "")


def _read_csv(data: bytes, cfg: Config) -> list[list]:
    if b"\x00" in data:
        raise FileRejected("CSVとして読めません(Excelブックの拡張子を .csv に変えたものではありませんか)。")
    text = None
    for enc in cfg.encodings:
        try:
            text = data.decode(enc)
            break
        except (UnicodeDecodeError, LookupError):
            continue
    if text is None:
        raise FileRejected(
            "文字コードを判別できません(" + " / ".join(cfg.encodings) + " で読めませんでした)。"
            "UTF-8 か Shift_JIS で保存し直してください。"
        )
    rows: list[list] = []
    try:
        for row in csv.reader(io.StringIO(text, newline="")):
            rows.append(row)
            if len(rows) > cfg.max_rows + 1:
                raise FileRejected(f"行数が上限({cfg.max_rows}行)を超えています。")
    except csv.Error as e:
        raise FileRejected(f"CSVの形式が壊れています: {e}") from None
    return rows


def _read_xlsx(data: bytes, cfg: Config) -> list[list]:
    # 遅延 import: CSV だけを扱うテストや利用で openpyxl の読み込みを待たせない
    from openpyxl import load_workbook

    if not data.startswith(b"PK"):
        raise FileRejected("Excelブック(.xlsx)として読めません。拡張子と中身が合っていません。")
    try:
        # xlsx は zip。小さなファイルが展開後に巨大になる細工(zip爆弾)を、開く前に弾く
        expanded = sum(i.file_size for i in zipfile.ZipFile(io.BytesIO(data)).infolist())
    except zipfile.BadZipFile:
        raise FileRejected("Excelブックを開けません(壊れているか、パスワード付きの可能性)。") from None
    if expanded > cfg.max_file_bytes * 10:
        raise FileRejected("展開後のサイズが大きすぎます。シートを分けるか、CSVで保存してください。")
    try:
        wb = load_workbook(io.BytesIO(data), read_only=True, data_only=True)
    except (zipfile.BadZipFile, KeyError, ValueError, OSError) as e:
        raise FileRejected(f"Excelブックを開けません(壊れているか、パスワード付きの可能性): {type(e).__name__}") from None
    try:
        if cfg.sheet:
            if cfg.sheet not in wb.sheetnames:
                raise FileRejected(f"シート「{cfg.sheet}」がありません。")
            ws = wb[cfg.sheet]
        else:
            ws = wb.worksheets[0] if wb.worksheets else None
            if ws is None:
                raise FileRejected("ワークシートがありません。")
        rows: list[list] = []
        for row in ws.iter_rows(values_only=True):
            rows.append(list(row))
            if len(rows) > cfg.max_rows + 1:
                raise FileRejected(f"行数が上限({cfg.max_rows}行)を超えています。")
        return rows
    finally:
        wb.close()

"""3種類の明細を読み、行を検証し、重複を隔離する。

SOLUTION #001 の pipeline.py(取り込み〜重複の隔離)を元にしている。違いは docs/reuse-notes.md。
"""

from __future__ import annotations

import hashlib
from collections import Counter, defaultdict
from dataclasses import dataclass, field
from decimal import Decimal
from pathlib import Path

from .config import DOCS, Config, DocSpec
from . import reading
from .normalize import PARSERS, header_key, is_blank
from .readers import FileRejected, read_table

SUPPORTED = (".csv", ".xlsx")
_TYPE_CATEGORY = {"amount": "金額不正", "quantity": "数量不正"}


class FatalError(Exception):
    """処理全体を止める誤り。出力は確定させない。"""


@dataclass
class Record:
    doc: str
    file: str
    row: int
    values: dict

    @property
    def key(self) -> tuple[str, str]:
        return (self.values["order_no"], self.values["item_code"])


@dataclass
class Reject:
    doc: str
    file: str
    row: int | None
    category: str
    reason: str
    raw: dict = field(default_factory=dict)
    # 発注番号と商品コードが読めた行だけ持つ。照合で、その組み合わせを「確認不能」にするために使う
    key: tuple[str, str] | None = None
    # 列がずれた行の、ありうる発注番号と商品コード。どの組み合わせかは、全部を読み終えてから決める
    possible: tuple[set, set] | None = None
    possible_keys: tuple = ()

    @property
    def keys(self) -> tuple:
        """この行を除外したために、数字がそろわなくなる組み合わせ。"""
        return (self.key,) if self.key else self.possible_keys


@dataclass
class FileReport:
    doc: str
    name: str
    sha256: str
    size: int
    status: str = "取り込み"  # 取り込み / 除外
    reason: str = ""
    rows: int = 0
    accepted: int = 0


@dataclass
class Intake:
    files: list[FileReport]
    ignored: list[str]
    records: dict  # doc -> list[Record]
    rejects: list[Reject]
    hashes: dict  # Path -> sha256
    # 請求書の合計との検算に通った読み取りファイルの数
    reading_checked: int = 0

    @property
    def unplaced_rows(self) -> int:
        """発注番号か商品コードが読めず、どの組み合わせの行か分からないまま除外した行の数。

        請求書の「合計」行のように害のないものが多いので、全件を確認不能にはしない。
        ただし一致と出た組み合わせに関係する行かもしれないので、件数は必ず人に見せる。
        """
        return sum(1 for r in self.rejects if r.row is not None and not r.keys)

    @property
    def failed_docs(self) -> list[str]:
        """読めなかったファイルがある種類。順序は発注・納品・請求。"""
        failed = {f.doc for f in self.files if f.status == "除外"}
        return [d for d in DOCS if d in failed]


def sha256(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def list_inputs(spec: DocSpec, cfg: Config) -> tuple[list[Path], list[str]]:
    rel = spec.folder.relative_to(cfg.input_dir)
    if not spec.folder.is_dir():
        raise FatalError(
            f"{spec.label}のフォルダが見つかりません: {spec.folder}。"
            f"{spec.label}の明細(.csv / .xlsx)を入れたフォルダを作ってください。"
        )
    targets, ignored = [], []
    for p in sorted(spec.folder.iterdir(), key=lambda x: x.name):
        # ~$ は Excel が開いている間に作る一時ファイル
        if p.name.startswith((".", "~$")) or p.is_dir():
            continue
        if p.is_symlink() or p.suffix.lower() not in SUPPORTED:
            # リンクは入力フォルダの外を読む経路になるので辿らない
            ignored.append(f"{rel}/{p.name}")
            continue
        targets.append(p)
    if not targets:
        raise FatalError(
            f"{spec.label}のフォルダに .csv / .xlsx がありません: {spec.folder}。"
            "発注・納品・請求の3つがそろわないと照合できません。"
        )
    return targets, ignored


def _map_header(header: list, spec: DocSpec) -> dict[str, int]:
    seen = defaultdict(list)
    for i, h in enumerate(header):
        seen[header_key(h)].append(i)
    mapping: dict[str, int] = {}
    missing: list[str] = []
    for col in spec.columns:
        hits = sorted({i for name in (col.label, *col.aliases) for i in seen.get(header_key(name), [])})
        if len(hits) > 1:
            names = "・".join(str(header[i]) for i in hits)
            raise FileRejected(
                f"「{col.label}」にあたる列が複数あります({names})。どれを使うか決められないため、片方を消すか設定の aliases を見直してください。"
            )
        if hits:
            mapping[col.key] = hits[0]
        elif col.required:
            missing.append(col.label)
    if missing:
        found = "・".join(str(h) for h in header if not is_blank(h)) or "(なし)"
        raise FileRejected(
            f"必須の列が見つかりません: {'・'.join(missing)}。このファイルの見出しは {found} です。"
            f"設定の [{spec.name}.aliases] に見出し名を足すか、ファイルの見出しを直してください。"
        )
    return mapping


def _possible_codes(spec: DocSpec, row: list, extra: int, mapping: dict[str, int]) -> tuple[set, set]:
    """列がずれた行の、ありうる発注番号と商品コード。

    どこで値が割れたかは分からないが、ずれる幅は 0 から extra まで。1つに決めて外すと、数字の欠けた
    本当の組み合わせが「一致」と出うるので、全部を候補にする。
    """
    def read(key: str) -> set:
        parse, start = PARSERS[spec.column(key).type], mapping[key]
        return {parse(cell) for cell in row[start:start + extra + 1] if not is_blank(cell)}

    return read("order_no"), read("item_code")


def _place_shifted_rows(records: dict, rejects: list[Reject]) -> None:
    """列がずれた行を、ほかの行に実際にある組み合わせと結び付ける。"""
    items = defaultdict(set)
    for key in [r.key for rs in records.values() for r in rs] + [r.key for r in rejects if r.key]:
        items[key[0]].add(key[1])
    for r in rejects:
        if r.possible:
            orders, codes = r.possible
            r.possible_keys = tuple(sorted((o, c) for o in orders for c in codes & items.get(o, set())))


def _process_rows(spec: DocSpec, name: str, body, width: int, mapping: dict[str, int], records, rejects, cfg: Config) -> None:
    for rowno, row in body:
        raw = {
            key: ("" if idx >= len(row) or row[idx] is None else str(row[idx]))
            for key, idx in mapping.items()
        }
        if len(row) > width:
            # どの値がどの見出しのものか決められない。ずれた値で照合に進むと「金額差」など的外れな理由になる
            rejects.append(Reject(
                spec.name, name, rowno, "列数超過", reading.too_many_columns(width, len(row)), raw,
                possible=_possible_codes(spec, row, len(row) - width, mapping),
            ))
            continue
        # 列が少ない行は、行末の空欄が省かれただけのことがあるので、足りない列を空として読む
        values, problems = {}, []
        for col in spec.columns:
            idx = mapping.get(col.key)
            cell = row[idx] if idx is not None and idx < len(row) else None
            if is_blank(cell):
                if col.required:
                    problems.append(("必須欠落", f"必須の「{col.label}」が空です。"))
                values[col.key] = None
                continue
            try:
                values[col.key] = PARSERS[col.type](cell)
            except ValueError as e:
                problems.append((_TYPE_CATEGORY.get(col.type, "形式不正"), f"「{col.label}」の{e}"))
        if not problems:
            problems = _check_signs(spec, values, cfg)
        if problems:
            order_no, item = values.get("order_no"), values.get("item_code")
            key = (order_no, item) if order_no and item else None
            rejects.append(Reject(spec.name, name, rowno, problems[0][0], " ".join(p[1] for p in problems), raw, key))
        else:
            records.append(Record(spec.name, name, rowno, values))


def _check_signs(spec: DocSpec, values: dict, cfg: Config) -> list[tuple[str, str]]:
    """マイナスの行は、原則として人に返す。合算に混ぜると差額の意味が変わるため。

    設定で returns = "net" にしたときだけ、形の決まったマイナス行を通す:
    納品は数量がマイナスの行(返品)、請求は数量と金額がマイナスで単価がプラスの行(赤伝)。
    発注のマイナスと、形の崩れたマイナス(金額だけマイナスなど)は、何を意味するか決められないので除外のまま。
    """
    if cfg.returns == "net" and values["qty"] < 0:
        if spec.name == "deliveries":
            return []
        if spec.name == "invoices" and values["amount"] < 0 and values["unit_price"] > 0:
            return []
    negative = [spec.column(k).label for k in ("qty", "unit_price", "amount") if values.get(k) is not None and values[k] < 0]
    if negative:
        return [(
            "返品・値引き",
            f"「{'・'.join(negative)}」がマイナスです。この行は計算に入れていません。"
            "この行を除いた数字では照合できないため、手で確認してください。",

        )]
    if values["qty"] == 0:
        return [("数量不正", "「数量」が 0 です。")]
    return []


def _isolate_duplicates(spec: DocSpec, records: list[Record], rejects: list[Reject]) -> list[Record]:
    groups = defaultdict(list)
    for r in records:
        groups[tuple(r.values[k] for k in spec.duplicate_key)].append(r)
    labels = "・".join(spec.column(k).label for k in spec.duplicate_key)
    kept: list[Record] = []
    for group in groups.values():
        if len(group) == 1:
            kept.append(group[0])
            continue
        where = "、".join(f"{g.file} {g.row}行目" for g in group)
        hint = "二重請求の可能性があります。" if spec.name == "invoices" else ""
        for g in group:
            # 1件も採用しない。どれが正しいか(本当に2回なのか)はツールには分からない
            rejects.append(
                Reject(
                    spec.name,
                    g.file,
                    g.row,
                    "重複",
                    f"{labels} が同じ行が {len(group)} 件あります({where})。{hint}正しい行だけを残してください。",
                    {k: _plain(v) for k, v in g.values.items()},
                    g.key,
                )
            )
    return kept


def _plain(value) -> str:
    if value is None:
        return ""
    if isinstance(value, Decimal):
        return format(value, "f")
    return str(value)


def load(cfg: Config) -> Intake:
    """入力を読む。何も書き込まない。"""
    # 先に3つのフォルダを全部確かめる。1つ読んでから「請求が無い」と止まるのを避ける
    listed = {name: list_inputs(cfg.docs[name], cfg) for name in DOCS}
    files: list[FileReport] = []
    ignored: list[str] = []
    records: dict = {}
    rejects: list[Reject] = []
    hashes: dict = {}
    try:
        totals, totals_data = reading.load_totals(cfg)
    except reading.TotalsError as e:
        raise FatalError(str(e)) from None
    if totals_data is not None:
        hashes[cfg.reading_totals] = sha256(totals_data)
    reading_checked = 0

    for name in DOCS:
        spec = cfg.docs[name]
        targets, skipped = listed[name]
        ignored += skipped
        doc_records: list[Record] = []
        for path in targets:
            shown = f"{spec.folder.name}/{path.name}"
            size = path.stat().st_size
            if size > cfg.max_file_bytes:
                report = FileReport(name, shown, "", size, "除外", f"サイズが上限({cfg.max_file_bytes // (1024 * 1024)}MB)を超えています。")
                files.append(report)
                rejects.append(Reject(name, shown, None, "ファイル除外", report.reason))
                continue
            data = path.read_bytes()
            digest = sha256(data)
            hashes[path] = digest
            report = FileReport(name, shown, digest, len(data))
            files.append(report)
            try:
                header, body = read_table(path, data, cfg)
                mapping = _map_header(header, spec)
            except FileRejected as e:
                report.status, report.reason = "除外", str(e)
                rejects.append(Reject(name, shown, None, "ファイル除外", str(e)))
                continue
            report.rows = len(body)
            if name == "invoices":
                entry = totals.pop(path.name, None)
                problem = None
                if entry is not None:
                    problem = reading.check(entry, body, mapping["amount"], len(header))
                elif path.name.startswith(cfg.reading_prefix):
                    # 検算を飛ばせる抜け道を作らない。読み取りの表は、控えがそろうまで照合に入れない
                    problem = (
                        f"AI が読み取った表({cfg.reading_prefix}…)ですが、合計の控え({cfg.reading_totals.name})に行がありません。"
                        "請求書に書いてある明細行数・税抜小計・消費税・税込合計を控えに足してください。"
                    )
                if problem:
                    report.status, report.reason = "除外", problem
                    rejects.append(Reject(name, shown, None, "読み取り不一致", problem))
                    continue
                if entry is not None:
                    reading_checked += 1
            _process_rows(spec, shown, body, len(header), mapping, doc_records, rejects, cfg)
        if name == "invoices":
            for entry in totals.values():
                # 控えにあるのに表が無い。読み取りが途中で止まったか、置き忘れ
                shown = f"{spec.folder.name}/{entry.file}"
                reason = f"合計の控えにある読み取りファイルが、{spec.folder.name} フォルダにありません。請求書を読み取り直すか、控えから行を消してください。"
                files.append(FileReport(name, shown, "", 0, "除外", reason))
                rejects.append(Reject(name, shown, None, "読み取り不一致", reason))
        doc_records = _isolate_duplicates(spec, doc_records, rejects)
        doc_records.sort(key=lambda r: (r.file, r.row))
        records[name] = doc_records

    _place_shifted_rows(records, rejects)

    accepted = Counter(r.file for rs in records.values() for r in rs)
    for report in files:
        report.accepted = accepted.get(report.name, 0)
    order = {d: i for i, d in enumerate(DOCS)}
    rejects.sort(key=lambda r: (order[r.doc], r.file, r.row or 0))
    return Intake(files, ignored, records, rejects, hashes, reading_checked)


def verify_unchanged(hashes: dict) -> None:
    """処理中に原本が書き換わっていたら、結果を確定させない。"""
    for path, digest in hashes.items():
        try:
            now = sha256(path.read_bytes())
        except OSError:
            now = None
        if now != digest:
            raise FatalError(
                f"処理中に入力ファイルが変更されました: {path.name}。ファイルを閉じてから、もう一度実行してください。"
            )

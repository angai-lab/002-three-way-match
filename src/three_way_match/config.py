"""設定ファイル(TOML)の読み込みと検証。

SOLUTION #001 は列を自由に定義できたが、照合では列の意味(発注番号・数量など)が決まっている。
利用者に書かせるのは「自分のファイルでの見出し名(aliases)」と端数処理だけにする。
"""

from __future__ import annotations

import re
import tomllib
from dataclasses import dataclass, field
from decimal import ROUND_CEILING, ROUND_FLOOR, ROUND_HALF_UP
from pathlib import Path

from .normalize import supplier_key

PERIOD_RE = re.compile(r"^[A-Za-z0-9][A-Za-z0-9_-]{0,31}$")
ROUNDINGS = {"floor": ROUND_FLOOR, "half_up": ROUND_HALF_UP, "ceil": ROUND_CEILING}
# マイナスの行(返品・赤伝)の扱い。既定は除外。差し引く決まりは業務ごとに違うので、設定に書いた人だけが使う
RETURNS = ("exclude", "net")
ROUNDING_LABELS = {"floor": "切り捨て", "half_up": "四捨五入", "ceil": "切り上げ"}

DOCS = ("orders", "deliveries", "invoices")
DOC_LABELS = {"orders": "発注", "deliveries": "納品", "invoices": "請求"}

# (key, 見出し, 型, 必須)
_ORDER_NO = ("order_no", "発注番号", "code", True)
_ITEM = ("item_code", "商品コード", "code", True)
_QTY = ("qty", "数量", "quantity", True)
_PRICE = ("unit_price", "単価", "amount", True)
_SUPPLIER = ("supplier", "仕入先", "text", False)
FIELDS = {
    "orders": (_ORDER_NO, _ITEM, ("item_name", "商品名", "text", False), _SUPPLIER, _QTY, _PRICE),
    "deliveries": (("delivery_no", "納品番号", "code", True), _ORDER_NO, _ITEM, _QTY),
    "invoices": (("invoice_no", "請求番号", "code", True), _ORDER_NO, _ITEM, _SUPPLIER, _QTY, _PRICE, ("amount", "金額", "amount", True)),
}
# この組み合わせが同じ行は「重複」として、どれも採用しない
DUPLICATE_KEYS = {
    "orders": ("order_no", "item_code"),
    "deliveries": ("delivery_no", "order_no", "item_code"),
    "invoices": ("invoice_no", "order_no", "item_code"),
}


class ConfigError(Exception):
    """設定の誤り。メッセージはそのまま利用者に見せる。"""


@dataclass(frozen=True)
class Column:
    key: str
    label: str
    aliases: tuple[str, ...]
    type: str
    required: bool


@dataclass(frozen=True)
class DocSpec:
    name: str
    label: str
    folder: Path
    columns: tuple[Column, ...]
    duplicate_key: tuple[str, ...]

    def column(self, key: str) -> Column:
        return next(c for c in self.columns if c.key == key)


@dataclass(frozen=True)
class Config:
    path: Path
    input_dir: Path
    output_dir: Path
    period: str
    rounding: str
    docs: dict
    encodings: tuple[str, ...]
    max_file_bytes: int
    max_rows: int
    reading_totals: Path = Path()
    reading_prefix: str = "read_"
    returns: str = "exclude"
    suppliers: dict = field(default_factory=dict)  # 比べる形にした別名 -> 設定に書いた名前
    sheet: str | None = None  # readers(SOLUTION #001 からのコピー)が参照する。常に先頭のシートを読む

    @property
    def rounding_mode(self):
        return ROUNDINGS[self.rounding]

    @property
    def rounding_label(self) -> str:
        return ROUNDING_LABELS[self.rounding]


def _table(data: dict, name: str) -> dict:
    value = data.get(name, {})
    if not isinstance(value, dict):
        raise ConfigError(f"設定の [{name}] は表(テーブル)として書いてください。")
    return value


def load_config(path: Path, period: str | None = None) -> Config:
    path = path.resolve()
    try:
        with path.open("rb") as f:
            data = tomllib.load(f)
    except FileNotFoundError:
        raise ConfigError(f"設定ファイルが見つかりません: {path}") from None
    except tomllib.TOMLDecodeError as e:
        raise ConfigError(f"設定ファイルの書き方に誤りがあります({path.name}): {e}") from None

    base = path.parent
    target, inp, out, rules = (_table(data, n) for n in ("target", "input", "output", "rules"))

    period = period or target.get("period")
    if not isinstance(period, str) or not PERIOD_RE.match(period):
        raise ConfigError(
            "照合する期間の名前を指定してください(設定の [target] period か、実行時の --period)。"
            "出力フォルダの名前になるので、半角の英数字・ハイフン・下線だけが使えます(例: 2026-11)。"
        )

    rounding = rules.get("rounding")
    if rounding not in ROUNDINGS:
        # 既定値を置かない。黙って決めると、差額の意味が会社の決まりとずれる
        raise ConfigError(
            "[rules] rounding に、1円未満の端数の扱いを書いてください: "
            '"floor"(切り捨て)/ "half_up"(四捨五入)/ "ceil"(切り上げ)。'
            "仕入先との取り決めに合わせます。分からなければ、過去の請求書で確かめてください。"
        )

    returns = rules.get("returns", "exclude")
    if returns not in RETURNS:
        raise ConfigError(
            '[rules] returns は "exclude"(マイナスの行を除外して人に返す。既定)か '
            '"net"(納品の返品と請求の赤伝を、同じ発注番号・商品コードの数量から差し引く)のどちらかで書いてください。'
        )

    input_dir = (base / inp.get("dir", "input")).resolve()
    output_dir = (base / out.get("dir", "out")).resolve()
    if output_dir == input_dir or input_dir in output_dir.parents:
        raise ConfigError("出力先を入力フォルダの中に置くことはできません(原本を守るため)。")

    docs = {}
    for name in DOCS:
        section = _table(data, name)
        folder = section.get("folder", name)
        if not isinstance(folder, str) or not folder or Path(folder).is_absolute() or ".." in Path(folder).parts:
            raise ConfigError(f"[{name}] folder は入力フォルダの中のフォルダ名で書いてください。")
        aliases = section.get("aliases", {})
        if not isinstance(aliases, dict):
            raise ConfigError(f"[{name}.aliases] は「列の名前 = [見出しのリスト]」の形で書いてください。")
        known = [f[0] for f in FIELDS[name]]
        for key in aliases:
            if key not in known:
                raise ConfigError(
                    f"[{name}.aliases] の「{key}」という列はありません。使えるのは {' / '.join(known)} です。"
                )
        columns = []
        for key, label, ctype, required in FIELDS[name]:
            names = aliases.get(key, [])
            if not isinstance(names, list) or not all(isinstance(a, str) for a in names):
                raise ConfigError(f"[{name}.aliases] {key} は文字列のリストで書いてください。")
            columns.append(Column(key, label, tuple(names), ctype, required))
        resolved = (input_dir / folder).resolve()
        if input_dir not in resolved.parents:
            # フォルダがリンクで、入力フォルダの外を指している場合もここで止まる
            raise ConfigError(f"[{name}] folder は入力フォルダの中のフォルダ名で書いてください。")
        docs[name] = DocSpec(name, DOC_LABELS[name], resolved, tuple(columns), DUPLICATE_KEYS[name])
    folders = [d.folder for d in docs.values()]
    if len(set(folders)) != len(folders):
        raise ConfigError("発注・納品・請求は、別々のフォルダに分けてください。")

    max_mb = inp.get("max_file_mb", 20)
    max_rows = inp.get("max_rows", 200_000)
    if not isinstance(max_mb, (int, float)) or max_mb <= 0 or not isinstance(max_rows, int) or max_rows <= 0:
        raise ConfigError("[input] max_file_mb と max_rows は正の数で指定してください。")
    encodings = inp.get("encodings", ["utf-8-sig", "cp932"])
    if not isinstance(encodings, list) or not encodings or not all(isinstance(e, str) for e in encodings):
        raise ConfigError("[input] encodings は文字コード名のリストで書いてください。")

    reading = _table(data, "reading")
    totals_name = reading.get("totals", "invoice_totals.csv")
    prefix = reading.get("prefix", "read_")
    if not isinstance(totals_name, str) or not totals_name.endswith(".csv") or Path(totals_name).name != totals_name:
        raise ConfigError("[reading] totals は、入力フォルダの直下に置く .csv のファイル名で書いてください。")
    if not isinstance(prefix, str) or not prefix:
        raise ConfigError("[reading] prefix は、AI が読み取った表のファイル名の頭に付ける文字で書いてください(例: read_)。")

    suppliers: dict = {}
    for canonical, names in _table(data, "suppliers").items():
        if not isinstance(names, list) or not all(isinstance(a, str) and a.strip() for a in names):
            raise ConfigError(f"[suppliers] 「{canonical}」は、別の書き方を文字列のリストで書いてください。")
        for name in (canonical, *names):
            key = supplier_key(name)
            if suppliers.setdefault(key, canonical) != canonical:
                raise ConfigError(
                    f"[suppliers] 「{name}」が、「{suppliers[key]}」と「{canonical}」の両方に書かれています。どちらか一方にしてください。"
                )

    return Config(
        path=path,
        input_dir=input_dir,
        output_dir=output_dir,
        period=period,
        rounding=rounding,
        docs=docs,
        encodings=tuple(encodings),
        max_file_bytes=int(max_mb * 1024 * 1024),
        max_rows=max_rows,
        reading_totals=input_dir / totals_name,
        reading_prefix=prefix,
        returns=returns,
        suppliers=suppliers,
    )

"""発注番号+商品コードごとに、発注・納品・請求を突き合わせて判定する。"""

from __future__ import annotations

from collections import Counter, defaultdict
from dataclasses import dataclass
from decimal import Decimal

from .config import DOC_LABELS, Config
from .intake import Intake
from .normalize import supplier_key

MATCH, WAITING, DIFF, UNKNOWN = "一致", "納品待ち", "差異あり", "確認不能"
VERDICTS = (MATCH, WAITING, DIFF, UNKNOWN)
# 表示の順序。届いていないだけ(納品待ち)は先頭の2つ
CATEGORIES = ("未納", "一部納品", "発注なし", "仕入先不一致", "過納", "過請求", "未請求", "一部未請求", "単価差", "金額差", "端数差")
_WAITING_ONLY = {"未納", "一部納品"}
ZERO = Decimal(0)
NO_SUPPLIER = "(仕入先の記載なし)"


@dataclass
class Line:
    order_no: str
    item_code: str
    item_name: str
    supplier: str
    ordered: Decimal | None  # None = 発注の記録がない
    delivered: Decimal
    invoiced: Decimal
    order_price: Decimal | None
    invoice_prices: tuple
    invoice_amount: Decimal
    expected: Decimal | None  # 納品数量 × 発注単価(端数処理後)。判断できないときは None
    diff: Decimal | None
    verdict: str
    categories: tuple
    note: str


@dataclass
class Outcome:
    lines: list[Line]

    def counts(self) -> dict[str, int]:
        c = Counter(line.verdict for line in self.lines)
        return {v: c.get(v, 0) for v in VERDICTS}

    def category_counts(self) -> dict[str, int]:
        c = Counter(cat for line in self.lines for cat in line.categories)
        return {cat: c[cat] for cat in CATEGORIES if c.get(cat)}

    def diff_total(self) -> Decimal:
        return sum((line.diff for line in self.lines if line.verdict == DIFF and line.diff is not None), ZERO)

    def by_supplier(self) -> list[tuple]:
        """(仕入先, 判定ごとの件数, 請求金額の合計, 差額の合計)。請求書1通ごとの見通しをつけるための表。

        差額は「差異あり」の行だけを足す。確認不能の行は数字がそろっていないので足さない。
        """
        groups: dict = {}
        for line in self.lines:
            g = groups.setdefault(line.supplier or NO_SUPPLIER, [Counter(), ZERO, ZERO])
            g[0][line.verdict] += 1
            g[1] += line.invoice_amount
            if line.verdict == DIFF and line.diff is not None:
                g[2] += line.diff
        # 仕入先が分からない行は最後に置く
        names = sorted(groups, key=lambda n: (n == NO_SUPPLIER, n))
        return [(n, {v: groups[n][0].get(v, 0) for v in VERDICTS}, groups[n][1], groups[n][2]) for n in names]

    @property
    def needs_review(self) -> bool:
        return any(line.verdict in (DIFF, UNKNOWN) for line in self.lines)


def num(value: Decimal) -> str:
    """人が読む文に入れる数。120.0 や 1.20E+2 と出さない。"""
    if value == value.to_integral_value():
        return str(int(value))
    return format(value.normalize(), "f")


def round_yen(value: Decimal, cfg: Config) -> Decimal:
    # 赤伝(マイナス)は、同じ数量のプラスの行を打ち消す金額になるように丸める。
    # 切り捨てをそのまま当てると −12312.5 が −12313 になり、元の請求 12312 と1円合わなくなる
    if value < 0:
        return -abs(value).quantize(Decimal(1), rounding=cfg.rounding_mode)
    return value.quantize(Decimal(1), rounding=cfg.rounding_mode)


def canonical_supplier(name: str, cfg: Config) -> str:
    """設定の [suppliers] に別名として書いてあれば、そこに書かれた名前に読み替える。"""
    return cfg.suppliers.get(supplier_key(name), name)


def match(intake: Intake, cfg: Config) -> Outcome:
    orders = {r.key: r for r in intake.records["orders"]}
    delivered = defaultdict(lambda: ZERO)  # 返品を差し引いたあとの数量
    returned = defaultdict(lambda: ZERO)  # 返品の数量(正の数)。returns = "net" のときだけ値が入る
    for r in intake.records["deliveries"]:
        delivered[r.key] += r.values["qty"]
        if r.values["qty"] < 0:
            returned[r.key] -= r.values["qty"]
    invoices = defaultdict(list)
    credited = defaultdict(lambda: ZERO)  # 赤伝の数量(正の数)
    for r in intake.records["invoices"]:
        invoices[r.key].append(r)
        if r.values["qty"] < 0:
            credited[r.key] -= r.values["qty"]

    # 除外された行がある組み合わせは、数字がそろっていない
    excluded = defaultdict(Counter)
    for rej in intake.rejects:
        for key in rej.keys:
            excluded[key][DOC_LABELS[rej.doc]] += 1
    failed = [DOC_LABELS[d] for d in intake.failed_docs]

    lines = []
    for key in sorted(set(orders) | set(delivered) | set(invoices) | set(excluded)):
        order = orders.get(key)
        inv = invoices.get(key, [])
        d_qty = delivered.get(key, ZERO)
        i_qty = sum((r.values["qty"] for r in inv), ZERO)
        i_amount = sum((r.values["amount"] for r in inv), ZERO)
        prices = tuple(sorted({r.values["unit_price"] for r in inv}))
        o_qty = order.values["qty"] if order else None
        o_price = order.values["unit_price"] if order else None
        supplier = (order.values.get("supplier") if order else None) or next(
            (r.values["supplier"] for r in inv if r.values.get("supplier")), ""
        )
        # 仕入先別の表で、同じ仕入先が書き方の違いで2行に分かれないようにする
        supplier = canonical_supplier(supplier, cfg) if supplier else supplier

        cats, notes = _compare(order, d_qty, inv, i_qty, cfg)
        expected = round_yen(d_qty * o_price, cfg) if order else None
        diff = i_amount - expected if expected is not None else None
        if order and not cats and diff != ZERO:
            # 行ごとに丸めた請求と、合計してから丸めたあるべき金額のずれ
            cats.append("端数差")
            notes.append(f"数量と単価は合っていますが、端数の扱いで {num(diff)} 円ずれています。")

        reasons = []
        ret, cre = returned.get(key, ZERO), credited.get(key, ZERO)
        if ret and d_qty <= ZERO:
            # 差し引きが 0 以下は、前の月の納品への返品・記録の漏れ・誤りのどれかで、道具には区別できない。
            # 「未納」や「一致」と言うと誤解を生むので、人に返す
            reasons.append(
                f"返品 {num(ret)} を差し引くと、納品数量が {num(d_qty)} になります(納品 {num(d_qty + ret)} − 返品 {num(ret)})。"
                "元の納品の記録がそろっているか、返品の数量が正しいかを確かめてください。"
            )
        elif ret:
            notes.append(f"返品 {num(ret)} を納品から差し引いています(納品 {num(d_qty + ret)} − 返品 {num(ret)} = {num(d_qty)})。")
        if cre and i_qty < ZERO:
            reasons.append(
                f"赤伝 {num(cre)} を差し引くと、請求数量が {num(i_qty)} になります(請求 {num(i_qty + cre)} − 赤伝 {num(cre)})。"
                "元の請求がこの期間に入っているかを確かめてください。"
            )
        elif cre:
            notes.append(f"赤伝 {num(cre)} を請求から差し引いています(請求 {num(i_qty + cre)} − 赤伝 {num(cre)} = {num(i_qty)})。")
        if key in excluded:
            parts = "、".join(f"{label} {n}行" for label, n in excluded[key].items())
            reasons.append(f"この組み合わせには除外された行があります({parts})。rejected.csv を見て原本を確かめてください。")
        if failed:
            reasons.append(f"読めなかった{'・'.join(failed)}のファイルがあります。全部そろえてから、もう一度実行してください。")
        if reasons:
            # 欠けた数字で出した差異や差額は、見せるとかえって誤解を生む
            verdict, cats, notes, expected, diff = UNKNOWN, [], reasons, None, None
        elif not cats:
            verdict = MATCH
        elif set(cats) <= _WAITING_ONLY:
            verdict = WAITING
        else:
            verdict = DIFF

        lines.append(
            Line(
                key[0], key[1],
                (order.values.get("item_name") or "") if order else "",
                supplier, o_qty, d_qty, i_qty, o_price, prices, i_amount, expected, diff,
                verdict, tuple(c for c in CATEGORIES if c in cats), " ".join(notes),
            )
        )
    return Outcome(lines)


def _compare(order, d_qty: Decimal, inv: list, i_qty: Decimal, cfg: Config) -> tuple[list[str], list[str]]:
    cats: list[str] = []
    notes: list[str] = []

    def add(cat: str, note: str) -> None:
        if cat not in cats:
            cats.append(cat)
            notes.append(note)

    if order is None:
        add("発注なし", "発注の記録にない組み合わせです。発注番号・商品コードの書き間違いか、発注の記録漏れを確かめてください。")
        return cats, notes

    o_qty, o_price = order.values["qty"], order.values["unit_price"]
    o_supplier = order.values.get("supplier")
    for r in inv:
        s = r.values.get("supplier")
        if o_supplier and s and supplier_key(canonical_supplier(s, cfg)) != supplier_key(canonical_supplier(o_supplier, cfg)):
            add(
                "仕入先不一致",
                f"発注した仕入先「{o_supplier}」と、請求してきた仕入先「{s}」の名前が違います。"
                "同じ会社の別の書き方なら、設定の [suppliers] に足してください。",
            )

    if d_qty == ZERO:
        add("未納", f"発注 {num(o_qty)} に対して、まだ納品の記録がありません。")
    elif d_qty < o_qty:
        # 「残り」と書くと、これから届く分に読める。返品を差し引いて減った場合もここを通るので、差だけを言う
        add("一部納品", f"発注 {num(o_qty)} に対して納品は {num(d_qty)}(発注より {num(o_qty - d_qty)} 少ない)。")
    elif d_qty > o_qty:
        add("過納", f"発注 {num(o_qty)} より {num(d_qty - o_qty)} 多く納品されています。")

    if i_qty > d_qty:
        add("過請求", f"請求数量 {num(i_qty)} が、納品数量 {num(d_qty)} より {num(i_qty - d_qty)} 多くなっています。")
    elif i_qty < d_qty:
        if i_qty == ZERO:
            add("未請求", f"納品 {num(d_qty)} に対して、請求がまだありません。")
        else:
            add("一部未請求", f"納品 {num(d_qty)} のうち、請求は {num(i_qty)} です。")

    for r in inv:
        price, qty, amount = r.values["unit_price"], r.values["qty"], r.values["amount"]
        if price != o_price:
            add("単価差", f"発注単価 {num(o_price)} 円に対して、請求単価は {num(price)} 円です。")
        calc = round_yen(qty * price, cfg)
        if amount != calc:
            add(
                "金額差",
                f"請求金額 {num(amount)} 円が、数量×単価の計算 {num(calc)} 円({cfg.rounding_label})と合いません。",
            )
    return cats, notes

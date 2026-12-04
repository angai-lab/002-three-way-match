"""架空のサンプルデータを作り直す。

店名・仕入先名・番号・数量・金額はすべて創作。実在の取引とは関係ない。
使い方: python tools/make_samples.py
請求書の PDF と画像を作り直すには reportlab と pillow が要る(pip install ".[samples]")。道具の本体は使わない。
"""

from pathlib import Path

from openpyxl import Workbook

ROOT = Path(__file__).resolve().parent.parent
OUT = ROOT / "sample-data" / "input"
INBOX = ROOT / "sample-data" / "inbox"

ORDERS = """発注番号,商品コード,商品名,仕入先,数量,単価
PO-1101,N-A5,A5ノート,サンプル紙業,100,120
PO-1101,N-B5,B5ノート,サンプル紙業,200,150
PO-1102,P-BK,ボールペン黒,サンプル筆記具,300,80
PO-1102,P-RD,ボールペン赤,サンプル筆記具,100,80
PO-1103,E-12,色鉛筆12色,サンプル画材,50,450
PO-1103,E-24,色鉛筆24色,サンプル画材,30,880
PO-1104,N-A5,A5ノート,サンプル紙業,60,120
PO-1105,T-15,マスキングテープ15mm,サンプル紙業,125,98.5
PO-1106,P-BL,ボールペン青,サンプル筆記具,100,80
PO-1107,S-01,スケッチブック,サンプル画材,40,600
"""

# 店で検品した記録。前半は Shift_JIS のCSV、後半は Excel。見出しも少し違う
DELIVERIES_1 = """納品書番号,発注No,品番,検品数
D-001,PO-1101,N-A5,100
D-001,PO-1101,N-B5,120
D-002,PO-1102,P-BK,300
D-002,PO-1102,P-RD,90
D-003,PO-1103,E-12,50
D-003,PO-1103,E-24,30
"""
DELIVERIES_2 = [
    ["納品番号", "発注番号", "商品コード", "数量"],
    ["D-004", "PO-1101", "N-B5", 80],     # B5ノートの残り。1回目と合わせて200
    ["D-005", "PO-1104", "N-A5", 60],
    ["D-006", "PO-1105", "T-15", 125],
    ["D-007", "PO-1107", "S-01", 40],
    ["D-008", "PO-1199", "X-99", 10],     # 発注の記録にない納品
    ["D-009", "PO-1104", "N-A5", -5],     # 返品。このツールは計算しない
]

# 仕入先から届く請求書。3社とも形が違う: PDF、メールの本文、紙をスキャンした画像。
# (番号, 仕入先, 行[発注番号, 商品コード, 商品名, 数量, 単価, 金額], 消費税, 形)
INVOICES = [
    {
        "no": "INV-K-11", "supplier": "サンプル紙業", "printed": "サンプル紙業 株式会社(架空)", "stem": "shigyo", "source": "seikyu_shigyo_2026-11.pdf",
        "lines": [
            ["PO-1101", "N-A5", "A5ノート", 100, "120", 12000],
            ["PO-1101", "N-B5", "B5ノート", 200, "150", 30000],
            ["PO-1104", "N-A5", "A5ノート", 60, "120", 7200],          # 5冊返品したのに、60冊のまま
            ["PO-1105", "T-15", "マスキングテープ15mm", 125, "98.5", 12313],  # 12312.5 を切り上げている
        ],
        "tax": 6151,
    },
    {
        "no": "INV-H-07", "supplier": "サンプル筆記具", "printed": "サンプル筆記具(架空)", "stem": "hikki", "source": "seikyu_hikki_2026-11.eml",
        "lines": [
            ["PO-1102", "P-BK", "ボールペン黒", 300, "85", 25500],     # 発注時は80円
            ["PO-1102", "P-RD", "ボールペン赤", 100, "80", 8000],      # 届いたのは90本
            ["", "", "お値引き", "", "", -500],                        # 発注番号の無い行
        ],
        "tax": 3300,
    },
    {
        "no": "INV-G-03", "supplier": "サンプル画材", "printed": "サンプル画材 有限会社(架空)", "stem": "gazai", "source": "seikyu_gazai_2026-11.png",
        "lines": [
            ["PO-1103", "E-12", "色鉛筆12色", 50, "450", 22500],
            ["PO-1103", "E-24", "色鉛筆24色", 30, "880", 26400],
            ["PO-1103", "E-24", "色鉛筆24色", 30, "880", 26400],       # 同じ明細が2回、請求書に載っている
        ],
        "tax": 7530,
    },
]
READ_HEADER = ["請求番号", "発注番号", "商品コード", "仕入先", "数量", "単価", "金額"]
TOTALS_HEADER = ["読み取りファイル", "元の請求書", "明細行数", "税抜小計", "消費税", "税込合計"]
BUYER = "サンプル雑貨店(架空) 御中"
FONT_CANDIDATES = [
    ROOT.parent.parent / "brand" / "fonts" / "NotoSansJP.ttf",
    Path("/System/Library/Fonts/ヒラギノ角ゴシック W4.ttc"),
    Path("C:/Windows/Fonts/meiryo.ttc"),
    Path("/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc"),
]


def yen(n) -> str:
    return f"{n:,}"


def subtotal(inv) -> int:
    return sum(line[5] for line in inv["lines"])


def _pdf(path: Path, inv, font_path: Path | None) -> None:
    """文字が選べる、ふつうの PDF の請求書。"""
    from reportlab.lib.pagesizes import A4
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.cidfonts import UnicodeCIDFont
    from reportlab.pdfgen import canvas

    # フォントを埋め込む。埋め込まないと、開く環境によって日本語が表示されない
    f = "HeiseiKakuGo-W5"
    if font_path and font_path.suffix == ".ttf":
        from reportlab.pdfbase.ttfonts import TTFont

        pdfmetrics.registerFont(TTFont("JP", str(font_path)))
        f = "JP"
    else:
        pdfmetrics.registerFont(UnicodeCIDFont(f))
    c = canvas.Canvas(str(path), pagesize=A4, invariant=1)  # invariant: 作り直しても同じバイト列にする
    c.setAuthor("sample"); c.setTitle("invoice sample (fictional)")
    w, h = A4
    c.setFont(f, 20); c.drawString(60, h - 80, "御 請 求 書")
    c.setFont(f, 10)
    c.drawRightString(w - 60, h - 70, f"請求書番号: {inv['no']}")
    c.drawRightString(w - 60, h - 86, "発行日: 2026年11月30日")
    c.drawRightString(w - 60, h - 110, inv["printed"])
    c.setFont(f, 13); c.drawString(60, h - 130, BUYER)
    c.setFont(f, 10); c.drawString(60, h - 150, "下記のとおりご請求申し上げます。(2026年11月分)")
    cols = [60, 150, 205, 345, 400, 460]
    heads = ["貴社発注番号", "品番", "品名", "数量", "単価", "金額"]
    y = h - 190
    c.line(60, y + 14, w - 60, y + 14)
    for x, t in zip(cols, heads):
        c.drawString(x, y, t)
    c.line(60, y - 6, w - 60, y - 6)
    for line in inv["lines"]:
        y -= 22
        po, code, name, qty, price, amount = line
        c.drawString(cols[0], y, po); c.drawString(cols[1], y, code); c.drawString(cols[2], y, name)
        c.drawRightString(cols[3] + 30, y, str(qty)); c.drawRightString(cols[4] + 40, y, price)
        c.drawRightString(w - 60, y, yen(amount))
    y -= 10
    c.line(60, y, w - 60, y)
    sub = subtotal(inv)
    for label, value in (("小計(税抜)", sub), ("消費税(10%)", inv["tax"]), ("ご請求金額(税込)", sub + inv["tax"])):
        y -= 20
        c.drawString(cols[3], y, label); c.drawRightString(w - 60, y, yen(value) + " 円")
    c.setFont(f, 8); c.drawString(60, 60, "この請求書は、動作確認用に作った架空のものです。実在の会社・取引とは関係ありません。")
    c.save()


def _eml(path: Path, inv) -> None:
    """明細を本文に書いて送ってくる仕入先。"""
    rows = []
    for po, code, name, qty, price, amount in inv["lines"]:
        if po:
            rows.append(f"・ご注文番号 {po} / {code} {name}\n    {qty}本 × @{price}円 = {yen(amount)}円")
        else:
            rows.append(f"・{name}\n    {yen(amount)}円")
    sub = subtotal(inv)
    body = f"""サンプル雑貨店(架空)
ご担当者様

いつもお世話になっております。サンプル筆記具(架空)経理担当です。
2026年11月分のご請求内容をお送りします。

請求書番号: {inv['no']}

{chr(10).join(rows)}

小計(税抜)   {yen(sub)}円
消費税(10%)  {yen(inv['tax'])}円
ご請求金額    {yen(sub + inv['tax'])}円(税込)

お支払期日は12月末日です。よろしくお願いいたします。

※このメールは、動作確認用に作った架空のものです。実在の会社・取引とは関係ありません。
"""
    head = (
        "From: keiri@sample-hikki.example\n"
        "To: shiire@sample-zakka.example\n"
        "Subject: =?utf-8?b?" + __import__("base64").b64encode("【ご請求】2026年11月分".encode()).decode() + "?=\n"
        "Date: Mon, 30 Nov 2026 10:12:00 +0900\n"
        "MIME-Version: 1.0\n"
        "Content-Type: text/plain; charset=utf-8\n"
        "Content-Transfer-Encoding: 8bit\n\n"
    )
    path.write_bytes((head + body).replace("\n", "\r\n").encode("utf-8"))


def _scan(path: Path, inv, font_path: Path) -> None:
    """紙で届いた請求書を、複合機でスキャンした、という体の画像。少し傾いていて、少し汚れている。"""
    import random

    from PIL import Image, ImageDraw, ImageFilter, ImageFont

    rnd = random.Random(7)  # 作り直しても同じ画像にする
    W, H = 1240, 1754
    img = Image.new("L", (W, H), 250)
    d = ImageDraw.Draw(img)
    big, mid, small = (ImageFont.truetype(str(font_path), s) for s in (44, 24, 18))
    d.text((90, 110), "請 求 書", font=big, fill=20)
    d.text((W - 90, 110), f"No. {inv['no']}", font=mid, fill=20, anchor="ra")
    d.text((W - 90, 150), "2026年11月30日", font=mid, fill=20, anchor="ra")
    d.text((W - 90, 210), inv["printed"], font=mid, fill=20, anchor="ra")
    d.text((90, 240), BUYER, font=mid, fill=20)
    cols = [90, 290, 400, 700, 850, 1150]
    heads = ["発注番号", "品番", "品名", "数量", "単価", "金額"]
    y = 340
    d.line((90, y - 12, W - 90, y - 12), fill=40, width=2)
    for i, (x, t) in enumerate(zip(cols, heads)):
        d.text((x, y), t, font=mid, fill=20, anchor="ra" if i >= 3 else "la")
    d.line((90, y + 40, W - 90, y + 40), fill=40, width=2)
    for po, code, name, qty, price, amount in inv["lines"]:
        y += 62
        d.text((cols[0], y), po, font=mid, fill=20); d.text((cols[1], y), code, font=mid, fill=20)
        d.text((cols[2], y), name, font=mid, fill=20)
        d.text((cols[3], y), str(qty), font=mid, fill=20, anchor="ra")
        d.text((cols[4], y), price, font=mid, fill=20, anchor="ra")
        d.text((cols[5], y), yen(amount), font=mid, fill=20, anchor="ra")
        d.line((90, y + 44, W - 90, y + 44), fill=170, width=1)
    sub = subtotal(inv)
    y += 40
    for label, value in (("小計(税抜)", sub), ("消費税 10%", inv["tax"]), ("合計(税込)", sub + inv["tax"])):
        y += 52
        d.text((cols[3], y), label, font=mid, fill=20, anchor="ra")
        d.text((cols[5], y), "¥" + yen(value), font=mid, fill=20, anchor="ra")
    d.text((90, H - 120), "この請求書は、動作確認用に作った架空のものです。実在の会社・取引とは関係ありません。", font=small, fill=60)
    img = img.rotate(1.3, resample=Image.BICUBIC, fillcolor=250)
    px = img.load()
    for _ in range(9000):  # ごみ
        px[rnd.randrange(W), rnd.randrange(H)] = rnd.randrange(120, 230)
    img = img.filter(ImageFilter.GaussianBlur(0.6))
    img.save(path, optimize=True)


def _read_csv(path: Path, inv) -> None:
    lines = [",".join(READ_HEADER)]
    for po, code, _name, qty, price, amount in inv["lines"]:
        # 読み取った表には、請求書に印字された名前をそのまま写す(発注の記録の書き方に合わせない)
        lines.append(",".join([inv["no"], po, code, inv["printed"], str(qty), price, str(amount)]))
    path.write_bytes(("\r\n".join(lines) + "\r\n").encode("utf-8-sig"))


def _xlsx(path: Path, title: str, rows: list) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = title
    for row in rows:
        ws.append(row)
    wb.save(path)


def main() -> None:
    for name in ("orders", "deliveries", "invoices"):
        (OUT / name).mkdir(parents=True, exist_ok=True)
    INBOX.mkdir(parents=True, exist_ok=True)
    crlf = lambda s: s.replace("\n", "\r\n")  # noqa: E731
    (OUT / "orders" / "hacchu_2026-11.csv").write_bytes(crlf(ORDERS).encode("utf-8-sig"))
    (OUT / "deliveries" / "kenpin_zenhan.csv").write_bytes(crlf(DELIVERIES_1).encode("cp932"))
    _xlsx(OUT / "deliveries" / "kenpin_kouhan.xlsx", "検品", DELIVERIES_2)

    font = next((p for p in FONT_CANDIDATES if p.exists()), None)
    totals = [",".join(TOTALS_HEADER)]
    for inv in INVOICES:
        src = INBOX / inv["source"]
        if src.suffix == ".pdf":
            _pdf(src, inv, font)
        elif src.suffix == ".eml":
            _eml(src, inv)
        elif font:
            _scan(src, inv, font)
        else:
            print(f"日本語のフォントが見つからないため、{src.name} は作り直していません(同梱のものをそのまま使えます)。")
        # 同梱する「読み取り結果」。請求書に書いてあるとおりの内容で、AI に読ませた結果と一致することを確かめてある
        name = f"read_{inv['stem']}.csv"
        _read_csv(OUT / "invoices" / name, inv)
        sub = subtotal(inv)
        totals.append(",".join([name, inv["source"], str(len(inv["lines"])), str(sub), str(inv["tax"]), str(sub + inv["tax"])]))
    (OUT / "invoice_totals.csv").write_bytes(("\r\n".join(totals) + "\r\n").encode("utf-8-sig"))
    print(f"作成しました: {OUT} と {INBOX}")


if __name__ == "__main__":
    main()

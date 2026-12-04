"""仕入先の名前の比べ方。発注の記録は略称、請求書は正式名、という違いを食い違いと言わない。

AI に請求書を読ませる試しで、3回のうち2回、請求書の表記どおり「…株式会社」と写されて
「仕入先不一致」が7件出た(docs/process-log.md)。写し方ではなく、比べ方の側を直した。
"""

import pytest
from conftest import delivery, invoice, order


def run(ws, ordered, invoiced):
    ws.orders(order(supplier=ordered))
    ws.deliveries(delivery())
    ws.invoices(invoice(supplier=invoiced))
    code = ws.run()
    return code, ws.one()


@pytest.mark.parametrize(
    "invoiced",
    ["サンプル商事 株式会社", "株式会社サンプル商事", "㈱サンプル商事", "(株)サンプル商事", "サンプル商事　有限会社", "ｻﾝﾌﾟﾙ商事"],
)
def test_corporate_form_and_spacing_are_not_a_mismatch(ws, invoiced):
    code, row = run(ws, "サンプル商事", invoiced)
    assert (code, row["判定"]) == (0, "一致")


def test_other_differences_are_still_reported_with_both_names(ws):
    code, row = run(ws, "サンプル商事", "サンプル商事 大阪支店")
    assert (code, row["判定"], row["差異"]) == (1, "差異あり", "仕入先不一致")
    assert "サンプル商事 大阪支店" in row["説明"] and "[suppliers]" in row["説明"]


def test_alias_written_by_a_person_makes_them_the_same(ws):
    ws.edit_config("[suppliers]\n", '[suppliers]\n"サンプル商事" = ["サンプル商事 大阪支店", "旧サンプル物産"]\n')
    code, row = run(ws, "サンプル商事", "旧サンプル物産(株)")
    assert (code, row["判定"]) == (0, "一致")


def test_supplier_sheet_groups_invoice_only_rows_under_the_written_name(ws):
    ws.edit_config("[suppliers]\n", '[suppliers]\n"サンプル商事" = ["サンプル商事 大阪支店"]\n')
    ws.orders(order())
    ws.deliveries(delivery())
    ws.invoices(invoice(), invoice("INV-2", "PO-404", "X", supplier="サンプル商事 大阪支店"))
    ws.run()
    assert {r["仕入先"] for r in ws.read("match_result.csv")} == {"サンプル商事"}


def test_one_name_under_two_suppliers_stops_with_code_2(ws, capsys):
    ws.edit_config("[suppliers]\n", '[suppliers]\n"A商事" = ["共通の名前"]\n"B商事" = ["共通の名前"]\n')
    ws.orders(order())
    ws.deliveries(delivery())
    ws.invoices(invoice())
    assert ws.run() == 2
    assert "共通の名前" in capsys.readouterr().err

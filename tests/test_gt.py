"""GT Bank: made-up statements in the layout of the bank's website export (a web page named .xls)."""
import pandas as pd
import pytest

import config
import engine as e
import file_statements
from banks import gt
from services import sort_statements as ss

HEAD = ["Trans Date", "Reference", "Value Date", "Debit", "Credit", "Balance", "Remarks"]


def pay(invoice, ref):
    return f"TRANSFER IREMBO PAYMENT BILLID: {invoice} BANKREF: {ref}"


ROWS = [  # Trans Date, Reference, Value Date, Debit, Credit, Remarks
    ("03-Aug-2026", "GTWORLD01", "03-Aug-2026", 0, 5000, pay("886000000001", "GTWORLD01")),            # on time
    ("04-Aug-2026", "GTWORLD02", "04-Aug-2026", 0, 2000, pay("886000000002", "GTWORLD02")),            # paid next day
    ("05-Aug-2026", "GTWORLD03", "05-Aug-2026", 0, 300, pay("886000000003", "GTWORLD03")),             # still NEW
    ("05-Aug-2026", "GTWORLD04", "05-Aug-2026", 0, 400, pay("876000000004", "GTWORLD04")),             # paid with MTN
    ("05-Aug-2026", "GTWORLD05", "05-Aug-2026", 0, 700, "TRANSFER FROM A CUSTOMER"),                   # no invoice
    ("06-Aug-2026", "0", "06-Aug-2026", 0, 900, "BILL PAYMENT-- FUND TRANSFER VIA USSD BY A NAME/ 886000000006/ 074"),
    ("06-Aug-2026", "GTWORLD07", "06-Aug-2026", 0, 1000, pay("886000000007", "GTWORLD07")),            # cancelled by
    ("06-Aug-2026", "GTWORLD07", "06-Aug-2026", 1000, 0, "REVERSAL"),                                  # this debit
    ("07-Aug-2026", "", "07-Aug-2026", 2000, 0, "ACCOUNT MAINTENANCE Charges"),
    ("07-Aug-2026", "", "07-Aug-2026", 0, 2000, "TRANSFER GTBANK REFUND TO IREMBO FOR MONTHLY MAINTENANCE FEE"),
    ("10-Aug-2026", "GTWORLD08", "09-Aug-2026", 0, 600, pay("886000000008", "GTWORLD08")),             # a Sunday
]
PAYS = [("886000000001", 5000, "2026-08-03 10:00:00", "GT", "SETTLED"),
        ("886000000002", 2000, "2026-08-05 09:00:00", "GT", "SETTLED"),
        ("886000000003", 300, "", "GT", "NEW"),
        ("876000000004", 400, "2026-08-05 12:00:00", "MTN", "SETTLED"),
        ("886000000006", 900, "2026-08-06 12:00:00", "GT", "PAID"),
        ("886000000008", 600, "2026-08-09 18:00:00", "GT", "PAID")]
WEEK = e.make_period("week", "2026-08-03")


def statement(rows=ROWS, currency="RWF", opening=100.0, start="01/Aug/2026", end="11/Aug/2026", printed="12/Aug/2026",
              head=HEAD, off=0):
    money = lambda v: f"{v:,.2f}" if v else "&nbsp;"
    balance, lines = opening, []
    for trans, ref, value, debit, credit, remarks in rows:
        balance += credit - debit
        cells = [trans, "'" + ref, value, money(debit), money(credit), f"{balance:,.2f}", remarks]
        lines.append('<tr style="color:Black;">' + "".join(f"<td>{c}</td>" for c in cells) + "</tr>")
    if off:
        lines[-1] = lines[-1].replace(f"{balance:,.2f}", f"{balance + off:,.2f}")
    return f"""<!DOCTYPE html><html><body><table><tr><td colspan="3"><table><tr><td>GUARANTY TRUST BANK (RWANDA) PLC<br />
        <span id="lblAcctName">Account Name: A COMPANY</span></td></tr></table><table>
        <tr><td>Print Date: <span id="lblDate">{printed}</span></td></tr>
        <tr><td>Currency: <span id="lblCurrency">{currency}</span></td></tr>
        <tr><td>Period: <span id="lblPeriod1">{start}      To</span>&nbsp;<span id="lblPeriod2">{end}</span></td></tr>
        <tr><td><span id="lblOpenBal">{opening:,.2f}</span></td></tr></table><table><tr><td><table id="dgtrans">
        <tr>{"".join(f"<td>{h}</td>" for h in head)}</tr>{"".join(lines)}</table></td></tr></table>
        <table><tr><td>P.O.BOX 1, KIGALI</td></tr></table></td></tr></table></body></html>""".encode()


def payments(rows=PAYS):
    cols = ["invoice_number", "transaction_id", "amount", "currency", "payment_status", "description", "expiry_at",
            "created_at", "settled_at", "paid_at", "name", "transaction_reference", "provider_reference",
            "payment_channel", "payment_provider", "transaction_status"]
    out = [",".join(cols)]
    for inv, amount, paid, provider, status in rows:
        out.append(",".join([inv, "T" + inv, str(amount), "RWF", status, "", "", "2026-08-01 08:00:00", "", paid,
                             "RSSB", "", "M" + inv[-3:], "GT_USSD", provider, "SUCCESSFUL"]))
    return e.read_payment_file("p.csv", "\n".join(out).encode(), "GT")


def read(content, name="9990000001.xls"):
    return e.read_bank_file(name, content, "GT")


def run(tmp_path, *files):
    return e.run(tmp_path / "base", WEEK, [*files, payments()], require_review=False, bank="GT",
                 report_dir=tmp_path / "r")


def counts(res, title):
    t = res.blocks[0][2][title]
    return int(dict(zip(t["Currency"].fillna("All"), t["Number of Transactions"]))["RWF"])


def test_only_the_payments_are_kept():
    f = read(statement())
    rows = gt.clean_statement(f.data)
    assert f.rows == 7 and f.currency == "RWF" and f.other_credits == 2      # a cancelled payment, a refund of charges
    assert rows["invoice_number"].fillna("").tolist() == ["886000000001", "886000000002", "886000000003",
                                                          "876000000004", "", "886000000006", "886000000008"]
    assert rows.loc[0, "Reference"] == "GTWORLD01" and rows.loc[0, "Credit"] == 5000
    assert gt.channel(rows).tolist()[0] == "GTWorld app" and gt.channel(rows).tolist()[5] == "USSD"


def test_a_failed_transfer_taken_back_is_not_a_payment(tmp_path):
    came = lambda invoice, amount: ("06-Aug-2026", "0", "06-Aug-2026", 0, amount, f"BILL PAYMENT-- BY A NAME/ {invoice}/ 070")
    back = lambda invoice, amount: ("11-Aug-2026", "0", "11-Aug-2026", amount, 0,
                                    f"TRANSFER FAILED TRANSFER ON 06-08-2026/ BY A NAME/ {invoice}/ 070")
    rows = [*ROWS, came("886000000011", 800), came("886000000011", 800), came("886000000012", 800),
            came("886000000013", 500), back("886000000011", 800), back("886000000011", 800), back("886000000013", 400)]
    f = read(statement(rows))
    left = gt.clean_statement(f.data)["invoice_number"].dropna().tolist()
    assert "886000000011" not in left                            # both credits were taken back
    assert left[-2:] == ["886000000012", "886000000013"]         # another invoice, another amount: still payments
    paid = payments([*PAYS, ("886000000012", 800, "2026-08-06 12:00:00", "GT", "PAID"), ("886000000013", 500, "", "GT", "NEW")])
    res = e.run(tmp_path / "base", WEEK, [f, paid], require_review=False, bank="GT", report_dir=tmp_path / "r")
    got = {title: counts(res, title) for title in res.blocks[0][2]}
    assert got["Overall processed payments"] == 9 == (got["Overall notifications received by Irembo"]
                                                      + got["Pending notifications"] + got["Duplicate Payment"])


def test_the_day_the_statement_was_printed_is_not_covered():
    f = read(statement())
    assert (f.first, f.last) == (pd.Timestamp("2026-08-01"), pd.Timestamp("2026-08-11"))
    f = read(statement(end="12/Aug/2026"))                       # the bank can still cancel what it shows for today
    assert f.last == pd.Timestamp("2026-08-11")
    assert read(statement(rows=[])).rows == 0                    # a period with no transaction


@pytest.mark.parametrize("content, words", [
    (statement(off=50), "does not add up"),
    (statement(currency="KES"), "currency of the account"),
    (statement(head=[*HEAD[:-1], "Details"]), "columns have changed"),
    (b"<html><table><tr><td>another page</td></tr></table></html>", "not a GT Bank statement"),
])
def test_a_wrong_file_is_refused_with_a_plain_message(content, words):
    with pytest.raises(e.ReconError, match=words):
        read(content)


def test_the_figures(tmp_path):
    res = run(tmp_path, read(statement()))
    got = {title: counts(res, title) for title in res.blocks[0][2]}
    assert got == {"Overall processed payments": 7, "Overall notifications received by Irembo": 4, "SLA Violated": 1,
                   "Pending notifications": 2, "Duplicate Payment": 1}      # pending: one NEW, one with no invoice
    assert got["Overall processed payments"] == (got["Overall notifications received by Irembo"]
                                                 + got["Pending notifications"] + got["Duplicate Payment"])


def test_statements_that_overlap_count_each_payment_once(tmp_path):
    again = read(statement(ROWS[:5], end="05/Aug/2026"), "first days.xls")
    assert counts(run(tmp_path, read(statement()), again), "Overall processed payments") == 7


def test_only_the_rwf_statement_is_required():
    chk = e.check_period(WEEK, [read(statement()), payments()], "GT", today="2026-09-01")
    assert chk.blocking == [] and any("USD" in t and "optional" in t for _, t in chk.lines)
    chk = e.check_period(WEEK, [read(statement([], currency="USD")), payments()], "GT", today="2026-09-01")
    assert any("RWF: no file added" in b for b in chk.blocking)


def test_gt_statements_are_read_from_drive_and_filed_by_month():
    assert e.option("GT", "DRIVE_SORT", False) and e.option("GT", "DRIVE_STATEMENTS", "") == "gt_statements_folder_id"
    assert "gt_statements_folder_id" in config.DriveSettings.__dataclass_fields__
    assert file_statements.BANKS["GT"] == "gt_statements_folder_id"
    assert ss.new_name(gt, read(statement()), "9990000001.xls") == "GT_RWF_2026-08-01_to_2026-08-11.xls"

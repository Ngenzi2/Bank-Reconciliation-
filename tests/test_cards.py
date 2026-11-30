"""Card payments (25/11/2026): IremboPay's card export against the gateways' exports (CyberSource, MPGS)."""
from pathlib import Path

import pandas as pd

from services import cards

APP_DIR = Path(__file__).resolve().parents[1] / "reconciliation_app"


def irembopay(rows):
    cols = ["invoice_number", "amount", "currency", "payment_status", "paid_at", "name", "provider_reference",
            "transaction_status"]
    return cards.read_irembopay(pd.DataFrame(rows, columns=cols))


def cs(rows):
    """CyberSource Transaction Search: (time, invoice, request id, amount, currency, applications, reason code)."""
    return pd.DataFrame([{"CyberSource Merchant ID": "bokc00052", "Date and Time": t, "Request ID": rid,
                          "Merchant Reference Number": inv, "Amount": amt, "Currency": cur, "Applications": apps,
                          "Reason Code": code, "Payment Method": "Visa", "Account Suffix": "1234"}
                         for t, inv, rid, amt, cur, apps, code in rows])


OK = "Card Payments - Authorization(Success),Card Payments - Settlement(Success)"
FAIL = "Card Payments - Authorization(Failed),Card Payments - Settlement(Not Run)"
STEP = "Payer Authentication Enrollment(Challenge),Card Payments - Authorization(Not Run)"
REQ = {k: f"79560{k}" + "0" * 16 for k in range(1, 9)}          # 22-digit request ids


def sample():
    pay = irembopay([
        ["886001", "50.00", "USD", "SETTLED", "2026-11-20 10:00:03", "GOR", REQ[1], "SUCCESSFUL"],
        ["886002", "1000.00", "RWF", "PAID", "2026-11-21 09:00:00", "RDB", REQ[2], "FAILED"],
        ["886002", "1000.00", "RWF", "PAID", "2026-11-21 09:05:00", "RDB", REQ[3], "SUCCESSFUL"],
        ["886003", "200.00", "USD", "PAID", "2026-11-22 12:00:00", "GOR", REQ[4], "SUCCESSFUL"],   # not charged
        ["886004", "75.00", "USD", "NEW", "2026-11-22 13:00:00", "GOR", REQ[5], "FAILED"],
        ["886009", "10.00", "USD", "SETTLED", "2026-11-18 08:00:00", "GOR", REQ[8], "SUCCESSFUL"],   # before the files
        ["886006", "10.00", "USD", "NEW", "2026-11-24 20:00:00", "GOR", "9" * 22, "FAILED"]])      # the file's last row
    gw = cards.read_gateway(cs([
        ("Nov 20 2026 10:00:01 AM SAST", "886001", REQ[1], "50.00", "USD", OK, "100"),
        ("Nov 21 2026 08:59:58 AM SAST", "886002", REQ[2], "1000", "RWF", FAIL, "204"),
        ("Nov 21 2026 09:04:58 AM SAST", "886002", REQ[3], "1000", "RWF", OK, "100"),
        ("Nov 22 2026 12:59:00 PM SAST", "886004", REQ[6], "", "", STEP, "475"),
        ("Nov 22 2026 01:00:00 PM SAST", "886004", REQ[5], "75.00", "USD", FAIL, "203"),
        ("Nov 23 2026 03:00:00 PM SAST", "886005", REQ[7], "20.00", "USD", OK, "100")]))     # not paid in IremboPay
    return pay, gw


def test_cybersource_attempts_in_kigali_time_with_the_error_in_words():
    _, gw = sample()
    assert gw.gateway.eq("CyberSource").all() and gw.time.iloc[0] == pd.Timestamp("2026-11-20 10:00:01")
    assert list(gw.status) == ["Charged", "Failed", "Charged", "Step", "Failed", "Charged"]
    assert gw.error.iloc[1] == "Insufficient funds" and gw.error.iloc[4] == "Declined by the card's bank"


def test_reconcile_successful_failed_and_what_does_not_match():
    pay, gw = sample()
    r = cards.reconcile(pay, gw, "2026-11-19", "2026-11-24")
    f = r["frames"]
    assert r["successful"] == 2 and r["successful_amounts"] == {"RWF": 1000.0, "USD": 50.0}
    assert list(f["Failed"].Invoice) == ["886004"] and f["Failed"].Error.iloc[0] == "Declined by the card's bank"
    assert f["Failed"].Amount.iloc[0] == 75.0                          # the amount from IremboPay
    assert list(f["Failed tries"].Invoice) == ["886002", "886004"] and list(f["Failed tries"]["Paid later"]) == ["Yes", "No"]
    assert list(f["Charged, not paid in IremboPay"].Invoice) == ["886005"]
    assert list(f["Paid in IremboPay, not charged"].Invoice) == ["886003"]
    assert "886009" not in set(f["Paid in IremboPay, not charged"].Invoice)   # before the gateway files: not compared
    assert r["issues"] == 2
    text = cards.slack_text(r)
    assert "Successful: *2* (RWF 1,000 + USD 50)" in text and "Declined by the card's bank 1" in text


def test_reversed_charge_and_an_amount_that_differs():
    pay = irembopay([["886010", "30.00", "USD", "PAID", "2026-11-20 10:00:00", "GOR", REQ[1], "SUCCESSFUL"],
                     ["886011", "500", "RWF", "PAID", "2026-11-20 11:00:00", "GOR", REQ[2], "FAILED"]])
    gw = cards.read_gateway(cs([
        ("Nov 20 2026 10:00:00 AM SAST", "886010", REQ[1], "35.00", "USD", OK, "100"),
        ("Nov 20 2026 11:00:00 AM SAST", "886011", REQ[2], "500", "RWF", OK, "100"),
        ("Nov 20 2026 11:01:00 AM SAST", "886011", REQ[3], "", "", "Card Payments - Full Authorization Reversal(Success)", "100")]))
    r = cards.reconcile(pay, gw, "2026-11-20", "2026-11-20")
    assert list(r["frames"]["Different amount"].Invoice) == ["886010"]
    assert list(r["frames"]["Charged then reversed"].Invoice) == ["886011"] and r["successful"] == 0


def test_mpgs_and_secure_acceptance_are_recognised():
    mpgs = pd.DataFrame([{"Merchant ID": "BOK000181", "Order ID": "886020-ab12", "Transaction ID": "t1",
                          "Transaction Date": "2026-11-20 10:00:00", "Payment Method": "Visa", "Transaction Type": t,
                          "Transaction Amount (amount only)": "54,940", "Transaction Amount (currency only)": "RWF",
                          "Transaction Gateway Response Code": resp, "Account Identifier": "471379xxxxxx0252",
                          "Acquirer Response Code": code, "Payer Authentication -  Authentication Status": "Authentication Successful"}
                         for t, resp, code in [("Authentication", "Approved", ""), ("Payment", "Declined (No Retry)", "51.0")]])
    g = cards.read_gateway(mpgs)
    assert list(g.status) == ["Failed"] and g.error.iloc[0] == "Insufficient funds" and g.amount.iloc[0] == 54940
    assert g.invoice.iloc[0] == "886020"
    sa = pd.DataFrame([{"Date and Time": "11-20-26 02:18:36 +08:00", "Merchant ID": "irembo1", "Merchant Reference No": "886021",
                        "Amount": "3990,340.00", "Currency": "RWF", "Request ID": "r", "Decision": "ACCEPT",
                        "Reason Code": "100", "Account Suffix": "3309"}])
    g = cards.read_gateway(sa)
    assert g.time.iloc[0] == pd.Timestamp("2026-11-19 20:18:36") and g.amount.iloc[0] == 3990340 and g.status.iloc[0] == "Charged"


def test_excel_report_has_every_sheet():
    pay, gw = sample()
    from openpyxl import load_workbook
    import io
    wb = load_workbook(io.BytesIO(cards.excel_bytes(cards.reconcile(pay, gw, "2026-11-19", "2026-11-24"))))
    assert wb.sheetnames == ["Summary", "Successful", "Failed", "Failed tries", "Charged, not paid in IremboPay",
                             "Paid in IremboPay, not charged"]          # no sheet for an empty list


def test_cards_are_on_the_reconciliation_page_with_a_gateway_choice():
    """30/11/2026: Cards is a bank of the Reconciliation page (step 1), with All / CyberSource / MPGS."""
    from streamlit.testing.v1 import AppTest
    at = AppTest.from_file(str(APP_DIR / "app.py"), default_timeout=120)
    at.session_state["bank_code"] = "CARD"
    at.session_state["step"] = 1
    at.session_state["report_label"] = "Week"
    at.session_state["picked"] = pd.Timestamp("2026-11-17").date()
    at.session_state["goto"] = "reconciliation"
    at.run()
    assert not at.exception, [x.value for x in at.exception]
    text = " ".join(str(m.value) for m in at.markdown)
    assert "Card payments Reconciliation" in text and "Gateway exports" in text
    gateway = [w for w in at.get("button_group") if getattr(w, "label", "") == "Gateway"]
    assert gateway and list(gateway[0].options) == ["All", "CyberSource", "MPGS"]


def test_one_account_chosen_and_payments_after_the_irembopay_file():
    """bokc00052 chosen: the payments of bokc00053 are not "paid in IremboPay, not charged"; a charge after the end
    of the IremboPay file is successful but not compared (25/11/2026)."""
    pay = irembopay([["886030", "50.00", "USD", "PAID", "2026-11-20 10:00:00", "GOR", REQ[1], "SUCCESSFUL"],
                     ["886031", "70.00", "USD", "PAID", "2026-11-20 11:00:00", "RDB", REQ[2], "SUCCESSFUL"]])
    raw = cs([("Nov 20 2026 10:00:00 AM SAST", "886030", REQ[1], "50.00", "USD", OK, "100"),
              ("Nov 20 2026 11:00:00 AM SAST", "886031", REQ[2], "70.00", "USD", OK, "100"),
              ("Nov 25 2026 09:00:00 AM SAST", "886032", REQ[3], "20.00", "USD", OK, "100")])
    raw.loc[1, "CyberSource Merchant ID"] = "bokc00053"
    r = cards.reconcile(pay, cards.read_gateway(raw), "2026-11-19", "2026-11-25", accounts=["bokc00052"])
    f = r["frames"]
    assert r["successful"] == 2 and r["issues"] == 0 and r["accounts"] == ["bokc00052"]
    assert f["Successful"].set_index("Invoice")["Invoice status"]["886032"].startswith("Not compared")
    assert "The IremboPay file ends 20/11 10:00" in cards.slack_text(r)    # bokc00053's payment set aside


def test_summary_tables_like_the_banks():
    pay, gw = sample()
    t = cards.summary_tables(cards.reconcile(pay, gw, "2026-11-19", "2026-11-24"))
    ok = t["Successful payments"]
    assert list(ok.columns) == ["Currency", "Number of Transactions", "Total Amount", "%"]
    assert ok.set_index("Currency").loc["RWF", "%"] == 1.0 and ok["Number of Transactions"].iloc[-1] == 2
    assert t["Failed payments by error"].Error.iloc[0] == "Declined by the card's bank"


def test_the_files_used_are_sheets_of_the_report():
    """25/11/2026: the IremboPay file and the gateway files, as uploaded, at the end of the report."""
    import io
    from openpyxl import load_workbook
    pay, gw = sample()
    raw_pay = pd.DataFrame({"invoice_number": ["886001"], "amount": ["50.00"]})
    raw_cs = cs([("Nov 20 2026 10:00:01 AM SAST", "886001", REQ[1], "50.00", "USD", OK, "100")])
    src = cards.source_sheets([raw_pay, raw_pay], [raw_cs, raw_cs])          # the same file twice: kept once
    assert list(src) == ["IremboPay file", "CyberSource file"] and len(src["CyberSource file"]) == 1
    wb = load_workbook(io.BytesIO(cards.excel_bytes(cards.reconcile(pay, gw, "2026-11-19", "2026-11-24"), sources=src)))
    assert wb.sheetnames[-2:] == ["IremboPay file", "CyberSource file"]
    assert wb["CyberSource file"]["A1"].value == "CyberSource Merchant ID" and wb["IremboPay file"]["A2"].value == "886001"


def test_a_failed_card_on_a_paid_invoice_was_paid_another_way():
    """25/11/2026 (Yvan): paid while the card failed = paid another way, not through this gateway; a charge the
    fraud rules reversed is a failed payment too."""
    pay = irembopay([["886040", "500", "RWF", "PAID", "2026-11-20 11:00:00", "GOR", REQ[1], "FAILED"],
                     ["886041", "20", "USD", "NEW", "2026-11-20 12:00:00", "GOR", REQ[2], "FAILED"]])
    gw = cards.read_gateway(cs([
        ("Nov 20 2026 11:00:00 AM SAST", "886040", REQ[1], "500", "RWF", OK + ",Decision Manager(Reject)", "481"),
        ("Nov 20 2026 11:00:02 AM SAST", "886040", REQ[3], "500", "RWF", "Card Payments - Full Authorization Reversal(Success)", "100"),
        ("Nov 20 2026 12:00:00 PM SAST", "886041", REQ[2], "20", "USD", FAIL, "204"),
        ("Nov 20 2026 01:00:00 PM SAST", "886042", REQ[4], "", "", STEP, "475")]))
    r = cards.reconcile(pay, gw, "2026-11-20", "2026-11-20")
    f = r["frames"]["Failed"].set_index("Invoice")
    assert f.loc["886040", "Error"] == "Rejected by the fraud rules (approved, then reversed)"
    assert list(f["Invoice afterwards"]) == ["Paid another way", "Not paid", cards.NO_RECORD]
    assert r["afterwards"] == {"Paid another way": 1, "Not paid": 1, cards.NO_RECORD: 1}
    assert "Failed on the gateway: *3* invoices (paid another way 1 · not paid 1 · no record" in cards.slack_text(r)


def test_an_invoice_charged_twice_is_to_refund_and_decline_reasons_are_ranked():
    """30/11/2026: two charges of one invoice: the one IremboPay recorded is kept, the other is to refund; the decline
    reasons count every failed try, most frequent first; payment per merchant is on the page and in Slack."""
    pay = irembopay([["886050", "3000", "RWF", "SETTLED", "2026-11-20 10:00:05", "GOR", REQ[2], "SUCCESSFUL"],
                     ["886051", "40.00", "USD", "PAID", "2026-11-21 10:00:00", "RDB", REQ[4], "SUCCESSFUL"]])
    gw = cards.read_gateway(cs([
        ("Nov 20 2026 10:00:00 AM SAST", "886050", REQ[1], "3000", "RWF", OK, "100"),
        ("Nov 20 2026 10:00:04 AM SAST", "886050", REQ[2], "3000", "RWF", OK, "100"),
        ("Nov 21 2026 09:58:00 AM SAST", "886051", REQ[3], "40.00", "USD", FAIL, "204"),
        ("Nov 21 2026 09:59:00 AM SAST", "886051", REQ[5], "40.00", "USD", FAIL, "204"),
        ("Nov 21 2026 09:59:30 AM SAST", "886051", REQ[6], "40.00", "USD", FAIL, "203"),
        ("Nov 21 2026 10:00:00 AM SAST", "886051", REQ[4], "40.00", "USD", OK, "100")]))
    r = cards.reconcile(pay, gw, "2026-11-19", "2026-11-24")
    twice = r["frames"][cards.CHARGED_TWICE]
    assert r["charged_twice"] == 1 and len(twice) == 2 and r["to_refund"] == {"RWF": 3000.0}
    assert list(twice.Refund) == ["Yes", "No: recorded in IremboPay"]      # REQ[2] is the one IremboPay recorded
    d = cards.decline_reasons(r)
    assert list(d.Error[:2]) == ["Insufficient funds", "Declined by the card's bank"]
    assert list(d["Failed tries"]) == [2, 1, 3] and d["Paid on a later try"].iloc[0] == 1
    assert "Charged more than once: *1*" in cards.slack_text(r) and "Top decline reasons: Insufficient funds 2" in cards.slack_text(r)
    m = cards.merchant_table(r)
    assert set(m["Merchant name"]) >= {"GOR", "RDB"}
    import openpyxl, io
    ws = openpyxl.load_workbook(io.BytesIO(cards.excel_bytes(r)))
    assert cards.CHARGED_TWICE in ws.sheetnames
    titles = {c.value for row in ws["Summary"].iter_rows() for c in row if isinstance(c.value, str)}
    assert cards.REFUND_TITLE in titles and cards.DECLINE_TITLE in titles


def test_the_mpgs_orders_export_is_read_too():
    """30/11/2026: MPGS's orders export (one row per order, its final status), e.g. in a May 2026 report."""
    orders = pd.DataFrame([
        {"Merchant ID": "BOK000181", "Order ID": "876142063948-ac5717a4", "Order Reference": "be02f3",
         "Order Status": "Captured", "Order Date": "2026-05-22 14:25:32", "Order Amount (amount only)": "50,000",
         "Order Amount (currency only)": "RWF", "Payment Method": "Visa", "Account Identifier": "471375xxxxxx3714",
         "Risk Assessment Result": "Accepted"},
        {"Merchant ID": "BOK000181", "Order ID": "876142715144", "Order Reference": "221e42", "Order Status": "Failed",
         "Order Date": "2026-05-22 22:35:11", "Order Amount (amount only)": "32,500",
         "Order Amount (currency only)": "RWF", "Payment Method": "Visa", "Account Identifier": "413213xxxxxx2115",
         "Risk Assessment Result": "Rejected"},
        {"Merchant ID": "BOK000181", "Order ID": "876142239243", "Order Reference": "", "Order Status":
         "Authentication Unsuccessful", "Order Date": "2026-05-22 15:11:18", "Order Amount (amount only)": "10,000",
         "Order Amount (currency only)": "RWF", "Payment Method": "Mastercard", "Account Identifier": "519896xxxxxx0051",
         "Risk Assessment Result": ""}])
    assert cards.kind_of(orders) == "mpgs_orders"
    g = cards.read_gateway(orders)
    assert list(g.status) == ["Charged", "Failed", "Failed"] and g.invoice.iloc[0] == "876142063948"
    assert g.amount.iloc[0] == 50000 and list(g.error[1:]) == ["Rejected by the fraud rules", "3-D Secure check failed"]


def test_cards_accept_an_irembopay_file_without_created_at():
    import engine
    cols = ["invoice_number", "amount", "currency", "paid_at", "payment_status", "payment_provider", "payment_channel",
            "provider_reference", "transaction_status", "name"]
    df = pd.DataFrame([["886000000001", "5000", "RWF", "2026-05-25 10:00:00", "SETTLED", "ONLINE_CARD",
                        "ONLINE_CARD_VISA", REQ[1], "SUCCESSFUL", "GOR"]], columns=cols)
    f = engine.read_payment_file("p.csv", df.to_csv(index=False).encode(), "CARD")
    assert f.rows == 1

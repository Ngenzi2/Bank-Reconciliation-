"""Cards as a bank on the Reconciliation page (30/11/2026): the gateway exports play the part of the statement."""
from pathlib import Path

import openpyxl
import pandas as pd

import engine
from banks import cards as card_bank

OK = "Card Payments - Authorization(Success),Card Payments - Settlement(Success)"
FAIL = "Card Payments - Authorization(Failed),Card Payments - Settlement(Not Run)"
REQ = {k: f"79560{k}" + "0" * 16 for k in range(1, 9)}


def cs_export(rows, account="bokc00052"):
    df = pd.DataFrame([{"CyberSource Merchant ID": account, "Date and Time": t, "Request ID": rid,
                        "Merchant Reference Number": inv, "Amount": amt, "Currency": cur, "Applications": apps,
                        "Reason Code": code, "Payment Method": "Visa", "Account Suffix": "1234"}
                       for t, inv, rid, amt, cur, apps, code in rows])
    return df.to_csv(index=False).encode()


def irembopay_export(rows):
    cols = ["invoice_number", "transaction_id", "amount", "currency", "payment_status", "description", "expiry_at",
            "created_at", "settled_at", "paid_at", "name", "transaction_reference", "provider_reference",
            "payment_channel", "payment_provider", "transaction_status"]
    data = [{"invoice_number": inv, "transaction_id": "B1", "amount": amt, "currency": cur, "payment_status": st,
             "description": "", "expiry_at": "", "created_at": paid or "2026-11-17 10:00:00", "settled_at": "",
             "paid_at": paid, "name": "GOR", "transaction_reference": "", "provider_reference": ref,
             "payment_channel": "ONLINE_CARD_VISA", "payment_provider": prov, "transaction_status": ts}
            for inv, amt, cur, st, paid, ref, prov, ts in rows]
    return pd.DataFrame(data, columns=cols).to_csv(index=False).encode()


def run(tmp_path):
    bank = engine.get_bank("CARD")
    stmt = cs_export([
        ("Nov 17 2026 10:00:00 AM SAST", "886000000001", REQ[1], "5000", "RWF", OK, "100"),       # matched
        ("Nov 17 2026 11:00:00 AM SAST", "886000000002", REQ[2], "40.00", "USD", FAIL, "204"),     # failed try
        ("Nov 17 2026 11:01:00 AM SAST", "886000000002", REQ[3], "40.00", "USD", OK, "100"),       # then charged
        ("Nov 18 2026 09:00:00 AM SAST", "886000000003", REQ[4], "1000", "RWF", OK, "100"),        # not paid (NEW)
        ("Nov 18 2026 09:00:04 AM SAST", "886000000004", REQ[5], "700", "RWF", OK, "100"),         # charged twice
        ("Nov 18 2026 09:00:09 AM SAST", "886000000004", REQ[6], "700", "RWF", OK, "100")])
    pay = irembopay_export([
        ("886000000001", "5000", "RWF", "SETTLED", "2026-11-17 10:00:02", REQ[1], "ONLINE_CARD", "SUCCESSFUL"),
        ("886000000002", "40.00", "USD", "PAID", "2026-11-17 11:01:03", REQ[3], "ONLINE_CARD", "SUCCESSFUL"),
        ("886000000003", "1000", "RWF", "NEW", "", REQ[4], "ONLINE_CARD", "FAILED"),
        ("886000000004", "700", "RWF", "PAID", "2026-11-18 09:00:10", REQ[6], "ONLINE_CARD", "SUCCESSFUL")])
    files = [engine.read_bank_file("cs.csv", stmt, bank), engine.read_payment_file("pay.csv", pay, bank)]
    return engine.run(tmp_path, engine.make_period("week", "2026-11-16"), files, bank=bank, report_dir=tmp_path,
                      require_review=False)


def test_cards_is_a_bank_of_the_app():
    assert "CARD" in engine.BANKS and engine.bank_name("CARD") == "Cards"
    assert engine.get_bank("CARD").FULL_NAME == "Card payments"


def test_a_gateway_export_is_read_as_a_statement():
    f = engine.read_bank_file("cs.csv", cs_export([("Nov 17 2026 10:00:00 AM SAST", "886000000001", REQ[1], "5000",
                                                     "RWF", OK, "100")]), "CARD")
    assert f.rows == 1 and f.balances["accounts"] == ["bokc00052"] and f.first == pd.Timestamp("2026-11-17")


def test_charges_matched_with_irembopay_like_a_bank(tmp_path):
    res = run(tmp_path)
    assert res.bank_rows == 5 and res.not_found == 0                  # 5 charges of 4 invoices
    sheets = res.sheets
    assert list(sheets["Pending notification"]["invoice_number"]) == ["886000000003"]
    assert len(sheets["Failed tries"]) == 1 and sheets["Failed tries"]["Paid later"].iloc[0] == "Yes"
    assert sheets["Why cards are declined"]["Error"].iloc[0] == "Insufficient funds"
    g = sheets[card_bank.PER_GATEWAY]
    total = g[g.Gateway == "All gateways"].iloc[0]
    assert total["Charged (processed)"] == 4 and total["Matched in IremboPay"] == 3 and total["Pending"] == 1
    assert total["Charged more than once"] == 1
    ws = openpyxl.load_workbook(res.report_file, read_only=True)["Summary-Weekly"]
    assert any(c == card_bank.PER_GATEWAY for row in ws.iter_rows(values_only=True) for c in row)


def test_the_second_charge_of_an_invoice_is_to_check(tmp_path):
    res = run(tmp_path)
    review = res.review if hasattr(res, "review") else None
    assert getattr(res, "to_review", 0) >= 1
    if review is not None and "Reason" in review:
        assert review["Reason"].astype(str).str.contains("charged again by the gateway").any()


def test_the_dashboard_reads_a_card_report(tmp_path):
    res = run(tmp_path)
    rep = engine.read_report(Path(res.report_file), engine.get_bank("CARD"))
    assert rep is not None


def test_the_check_step_lists_the_gateway_accounts():
    from streamlit.testing.v1 import AppTest
    app = Path(__file__).resolve().parents[1] / "reconciliation_app" / "app.py"
    at = AppTest.from_file(str(app), default_timeout=120)
    bank = engine.get_bank("CARD")
    stmt = engine.read_bank_file("cs.csv", cs_export([
        ("Nov 16 2026 10:00:00 AM SAST", "886000000001", REQ[1], "5000", "RWF", OK, "100"),
        ("Nov 22 2026 10:00:00 AM SAST", "886000000005", REQ[7], "500", "RWF", OK, "100")]), bank)
    pay = engine.read_payment_file("pay.csv", irembopay_export([
        ("886000000001", "5000", "RWF", "SETTLED", "2026-11-16 10:00:02", REQ[1], "ONLINE_CARD", "SUCCESSFUL")]), bank)
    at.session_state["bank_code"] = "CARD"
    at.session_state["step"] = 2
    at.session_state["report_label"] = "Week"
    at.session_state["picked"] = pd.Timestamp("2026-11-17").date()
    at.session_state["files"] = {f.digest: f for f in [stmt, pay]}
    at.session_state["goto"] = "reconciliation"
    at.run()
    assert not at.exception, [x.value for x in at.exception]
    text = " ".join(str(m.value) for m in at.markdown)
    assert "CyberSource bokc00052: 16/11 to 22/11 covered" in text and "MPGS BOK000181: no export added" in text


def test_one_gateway_chosen_checks_only_its_accounts_and_payments():
    """30/11/2026: Gateway = CyberSource in step 1: step 3 lists the CyberSource accounts only, and compares only the
    IremboPay payments made through CyberSource (an MPGS payment is not reported as missing)."""
    from streamlit.testing.v1 import AppTest
    app = Path(__file__).resolve().parents[1] / "reconciliation_app" / "app.py"
    at = AppTest.from_file(str(app), default_timeout=120)
    bank = engine.get_bank("CARD")
    stmt = engine.read_bank_file("cs.csv", cs_export([
        ("Nov 16 2026 10:00:00 AM SAST", "886000000001", REQ[1], "5000", "RWF", OK, "100"),
        ("Nov 22 2026 10:00:00 AM SAST", "886000000005", REQ[7], "500", "RWF", OK, "100")]), bank)
    pay = engine.read_payment_file("pay.csv", irembopay_export([
        ("886000000001", "5000", "RWF", "SETTLED", "2026-11-16 10:00:02", REQ[1], "ONLINE_CARD", "SUCCESSFUL"),
        ("886000000009", "900", "RWF", "SETTLED", "2026-11-17 10:00:02", "SESSION0002819041292E77021557I3",
         "ONLINE_CARD", "SUCCESSFUL")]), bank)                     # paid through MPGS: not this gateway's
    at.session_state["bank_code"] = "CARD"
    at.session_state["card_gateway"] = "CyberSource"
    at.session_state["step"] = 2
    at.session_state["report_label"] = "Week"
    at.session_state["picked"] = pd.Timestamp("2026-11-17").date()
    at.session_state["files"] = {f.digest: f for f in [stmt, pay]}
    at.session_state["goto"] = "reconciliation"
    at.run()
    assert not at.exception, [x.value for x in at.exception]
    text = " ".join(str(m.value) for m in at.markdown)
    assert "CyberSource bokc00052: 16/11 to 22/11 covered" in text and "MPGS BOK000181" not in text
    assert "not in the Cards statements" not in text


def test_a_one_gateway_report_is_saved_under_its_own_name():
    """30/11/2026: the MPGS-alone report is saved as "... - MPGS only": never the full report's name, so the
    dashboard (which reads only standard report names) keeps using the full card report."""
    from services import report_history

    class F:
        def __init__(self, i, n):
            self.id, self.name = i, n

    class Drive:
        def __init__(self):
            self.files = {}

        def find_or_create_folder(self, parent, name):
            return f"{parent}/{name}"

        def list_children(self, folder):
            return [F(i, n) for i, (n, _) in self.files.items()]

        def upload(self, folder, name, data, mime, replace_id=None):
            fid = replace_id or f"id{len(self.files)}"
            self.files[fid] = (name, data)
            return F(fid, name)

    drive = Drive()
    period = engine.make_period("week", "2026-11-25")
    out = report_history.save_part_report(drive, "root", "CARD", period, {"xlsx": b"x", "pdf": b"p"}, "MPGS")
    assert all(r.ok for r in out) and [r.name.endswith(" - MPGS only.xlsx") for r in out][0]
    assert all(report_history.parse_name(r.name) is None for r in out)        # not a standard report name
    again = report_history.save_part_report(drive, "root", "CARD", period, {"xlsx": b"y"}, "MPGS")
    assert again[0].replaced and len(drive.files) == 2


def test_check_looks_for_missing_days_inside_the_period_only():
    """01/12/2026: July with an export of 29/05 to 19/11 listed every day of June to November as missing for the
    MPGS accounts; only July's days count now, and rw_irembo_3ds is named as a CyberSource account."""
    from types import SimpleNamespace as NS
    bank = engine.get_bank("CARD")
    day = pd.Timestamp
    files = [NS(first=day("2026-05-29"), last=day("2026-11-19"), balances={"accounts": ["rw_irembo_3ds"]}),
             NS(first=day("2026-07-01"), last=day("2026-07-31"), balances={"accounts": ["BOK000181"]}),
             NS(first=day("2026-07-03"), last=day("2026-07-31"), balances={"accounts": ["BOK000182"]})]
    july = NS(start=day("2026-07-01"), last_day=day("2026-07-31"))
    _, lines, blocking = bank.check_files(files, period=july)
    text = [t for _, t in lines]
    assert "MPGS BOK000181: 01/07 to 31/07 covered" in text
    assert "MPGS BOK000182: no export for 01/07, 02/07" in text
    assert "CyberSource rw_irembo_3ds: 01/07 to 31/07 covered" in text
    assert "CyberSource bokc00052: no export added" in text and not blocking


# ---- 02/12/2026: three fixes taken from the notebook (Card Reconciliation: App vs Notebook) ----------------------
def _read(name, content):
    bank = engine.get_bank("CARD")
    return (engine.read_bank_file(name, content, bank) if name != "pay.csv"
            else engine.read_payment_file(name, content, bank))


def test_check_warns_when_an_account_file_stops_early():
    """Fix 1: bokc00052 stops at 15:46 on the last day; IremboPay has CyberSource payments after that time that no file
    has -> a warning on that account (not on bokc00053, whose file runs to the end)."""
    a = cs_export([("Nov 16 2026 09:00:00 AM SAST", "886000000001", REQ[1], "500", "RWF", OK, "100"),
                   ("Nov 22 2026 03:46:00 PM SAST", "886000000002", REQ[2], "500", "RWF", OK, "100")], "bokc00052")
    b = cs_export([("Nov 16 2026 09:00:00 AM SAST", "886000000003", REQ[3], "500", "RWF", OK, "100"),
                   ("Nov 22 2026 11:50:00 PM SAST", "886000000004", REQ[4], "500", "RWF", OK, "100")], "bokc00053")
    late = "7956099" + "0" * 15                                  # a CyberSource Request ID (22 digits) in no file
    pay = irembopay_export([
        ("886000000001", "500", "RWF", "PAID", "2026-11-16 09:00:02", REQ[1], "ONLINE_CARD", "SUCCESSFUL"),
        ("886000000002", "500", "RWF", "PAID", "2026-11-22 15:46:02", REQ[2], "ONLINE_CARD", "SUCCESSFUL"),
        ("886000000003", "500", "RWF", "PAID", "2026-11-16 09:00:02", REQ[3], "ONLINE_CARD", "SUCCESSFUL"),
        ("886000000004", "500", "RWF", "PAID", "2026-11-22 23:50:02", REQ[4], "ONLINE_CARD", "SUCCESSFUL"),
        ("886000000009", "500", "RWF", "PAID", "2026-11-22 18:30:00", late, "ONLINE_CARD", "SUCCESSFUL")])
    chk = engine.check_period(engine.make_period("week", "2026-11-16"),
                              [_read("a.csv", a), _read("b.csv", b), _read("pay.csv", pay)], engine.get_bank("CARD"),
                              today="2026-12-01")
    text = [t for _, t in chk.lines]
    assert any(t.startswith("CyberSource bokc00052: the file stops at 22/11 15:46") and "1 CyberSource card payment " in t
               for t in text), text
    assert not any(t.startswith("CyberSource bokc00053: the file stops") for t in text)


def test_mpgs_counts_the_try_irembopay_recorded():
    """Fix 2: MPGS charged one invoice twice; its Transaction ID never equals IremboPay's SESSION reference, so the
    charge counted is the one with the same amount that IremboPay recorded seconds later - not simply the first."""
    rows = pd.DataFrame({
        "invoice_number": ["876320711208"] * 2, "Gateway": ["MPGS"] * 2,
        "Charged at": pd.to_datetime(["2026-11-17 11:40:00", "2026-11-17 11:54:24"]),
        "Amount": [5000.0, 5000.0], "Gateway reference": ["t1", "t2"],
        "provider_reference": ["SESSION0002E90"] * 2, "amount": [5000.0] * 2,
        "paid_at": pd.to_datetime(["2026-11-17 11:54:27"] * 2)})
    reasons = card_bank.review_reasons(rows)
    assert reasons.iloc[1] == "" and reasons.iloc[0].startswith("Invoice credited again") and "t2" in reasons.iloc[0]


def test_a_payment_just_after_the_period_is_paid_later(tmp_path):
    """Fix 3: failed at 21:08 on the last day of the week, paid by card at 00:11 the next day: "Yes (after the
    period)", not a failure."""
    stmt = cs_export([
        ("Nov 17 2026 10:00:00 AM SAST", "886000000001", REQ[1], "500", "RWF", OK, "100"),
        ("Nov 22 2026 09:08:00 PM SAST", "886332083660", REQ[2], "700", "RWF", FAIL, "476"),
        ("Nov 23 2026 12:11:00 AM SAST", "886332083660", REQ[3], "700", "RWF", OK, "100")])
    pay = irembopay_export([
        ("886000000001", "500", "RWF", "PAID", "2026-11-17 10:00:02", REQ[1], "ONLINE_CARD", "SUCCESSFUL"),
        ("886332083660", "700", "RWF", "PAID", "2026-11-23 00:11:03", REQ[3], "ONLINE_CARD", "SUCCESSFUL")])
    engine.run(tmp_path, engine.make_period("week", "2026-11-16"), [_read("cs.csv", stmt), _read("pay.csv", pay)],
               bank=engine.get_bank("CARD"), report_dir=tmp_path, require_review=False)
    book = openpyxl.load_workbook(next(Path(tmp_path).rglob("*.xlsx")), read_only=True)
    cells = [str(c) for row in book["Failed tries"].iter_rows(values_only=True) for c in row if c is not None]
    assert "Yes (after the period)" in cells

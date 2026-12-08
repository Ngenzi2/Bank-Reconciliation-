"""Follow-up (22/10/2026): the pending and paid-twice items of the saved reports, decisions shared on Drive (here a
fake Drive), the figures and the Slack reminder."""
import json

import pandas as pd

from services import followup


def item(key, kind="Pending", amount=1000.0, cur="RWF", reported="2026-10-12", paid="2026-10-08", bank="IM", inv="886"):
    return {"key": key, "bank": bank, "type": kind, "invoice": inv, "reference": "", "amount": amount, "currency": cur,
            "paid_on": pd.Timestamp(paid), "merchant": "", "provider": "", "report": "r.xlsx",
            "reported": pd.Timestamp(reported)}


def test_summary_overdue_and_rate_after_follow_up():
    items = [item("a"), item("b", "Paid twice", 500), item("c", reported="2026-10-20"), item("d", cur="USD", amount=20)]
    dec = {"a": {"decision": "Received later"}, "b": {"decision": "Refunded"}}
    s = followup.summary(items, dec, today="2026-10-22", days=7)
    assert (s["total"], s["resolved"], s["open"]) == (4, 2, 2)
    assert s["overdue"] == 1 and s["oldest"] == 10                       # d: 10 days; c: 2 days
    assert s["open_amount"] == {"RWF": 1000.0, "USD": 20.0} and s["received_later"] == 1
    assert s["by_type"] == {"Pending": (2, 3), "Paid twice": (0, 1), followup.NOT_BILL: (0, 0)}


def test_reminder_lists_the_overdue_items():
    items = [item("a", amount=40000, inv="886111"), item("c", reported="2026-10-20")]
    text = followup.reminder_text(items, {}, days=7, today="2026-10-22")
    assert text.startswith("⚠️ 1 item open for more than 7 days: RWF 40,000")
    assert "invoice 886111" in text and "open 10 days" in text
    assert followup.reminder_text(items, {"a": {"decision": "Refunded"}}, 7, "2026-10-22").startswith("✅")


class FakeDrive:
    def __init__(self):
        self.files = {}

    def list_children(self, parent, name=None, folders_only=False):
        class F:
            pass
        out = []
        for fid, (n, _) in self.files.items():
            f = F(); f.id, f.name = fid, n
            out.append(f)
        return out

    def download(self, fid, mime="", http=None):
        return self.files[fid][1]

    def upload(self, parent, name, data, mime, replace_id=None, http=None):
        fid = replace_id or f"id{len(self.files)}"
        self.files[fid] = (name, data)


def test_decisions_are_merged_with_the_latest_on_drive():
    """27/11/2026: each person saves in their own file; everyone sees the decisions of every file."""
    drive = FakeDrive()
    followup.save_decisions(drive, "root", {"a": {"decision": "Refunded", "comment": "sent back"}}, "ann@irembo.com")
    followup.save_decisions(drive, "root", {"b": {"decision": "Received later", "comment": ""}}, "bob@irembo.com")
    dec, n_files = followup.load_decisions(drive, "root")
    assert set(dec) == {"a", "b"} and dec["a"]["by"] == "ann@irembo.com" and dec["a"]["comment"] == "sent back"
    names = sorted(n for n, _ in drive.files.values())
    assert n_files == 2 and names == ["Follow-up decisions - ann@irembo.com.json",
                                      "Follow-up decisions - bob@irembo.com.json"]
    followup.save_decisions(drive, "root", {"a": {"decision": ""}}, "ann@irembo.com")    # back to open
    assert set(followup.load_decisions(drive, "root")[0]) == {"b"}
    assert len(drive.files) == 2                                                         # her own file, replaced


def test_the_latest_decision_wins_whoever_saved_it(monkeypatch):
    """27/11/2026: the same item decided by two people: the later one counts; taking it back hides both."""
    drive = FakeDrive()
    times = iter(["2026-11-27 09:00", "2026-11-27 10:00", "2026-11-27 11:00"])

    class Clock:
        @staticmethod
        def now():
            class T:
                def strftime(self, fmt):
                    return next(times)
            return T()
    monkeypatch.setattr(followup, "datetime", Clock)
    followup.save_decisions(drive, "root", {"a": {"decision": "Received later", "comment": ""}}, "ann@irembo.com")
    followup.save_decisions(drive, "root", {"a": {"decision": "Refunded", "comment": "x"}}, "bob@irembo.com")
    dec = followup.load_decisions(drive, "root")[0]
    assert dec["a"]["decision"] == "Refunded" and dec["a"]["by"] == "bob@irembo.com"
    followup.save_decisions(drive, "root", {"a": {"decision": ""}}, "ann@irembo.com")    # Ann takes it back, later
    assert "a" not in followup.load_decisions(drive, "root")[0]                          # Bob's older one stays hidden


def test_the_old_shared_file_is_still_read():
    """27/11/2026: the decisions saved before (one shared file, made by one person) are kept and can be changed."""
    drive = FakeDrive()
    old = {"version": 1, "decisions": {"a": {"decision": "Refunded", "comment": "", "by": "divin@irembo.com",
                                             "at": "2026-11-20 10:00"}},
           "dashboard": {"at": "2026-11-20 11:00", "by": "divin@irembo.com", "keys": ["a"]}}
    drive.files["old"] = (followup.STORE_NAME, json.dumps(old).encode())
    assert followup.load_decisions(drive, "root")[0]["a"]["decision"] == "Refunded"
    assert followup.load_published(drive, "root")["keys"] == ["a"]
    followup.save_decisions(drive, "root", {"a": {"decision": "Received later", "comment": ""}}, "dianah@irembo.com")
    assert followup.load_decisions(drive, "root")[0]["a"]["decision"] == "Received later"
    assert json.loads(drive.files["old"][1]) == old                                      # the old file is never changed


def test_the_latest_dashboard_update_counts_and_names_are_shown():
    drive = FakeDrive()
    followup.save_decisions(drive, "root", {"a": {"decision": "Received later", "comment": ""}}, "ann@irembo.com",
                            "Ann Uwase")
    board = followup.publish(drive, "root", "bob@irembo.com", name="Bob Mugisha")
    assert board["keys"] == ["a"] and followup.load_published(drive, "root")["by"] == "bob@irembo.com"
    everyone = followup.load_all(drive, "root")
    assert everyone["names"] == {"ann@irembo.com": "Ann Uwase", "bob@irembo.com": "Bob Mugisha"}
    entry = {"by": "ann@irembo.com", "at": "2026-03-02 14:05"}
    assert followup.decided_by(entry, everyone["names"]) == "Ann Uwase · 2/03/26"
    assert followup.decided_by({"by": "d.teta@alustudent.com", "at": "2026-11-27 09:00"}, {}) == "d.teta · 27/11/26"
    assert followup.decided_by(None, {}) == ""


def test_latest_version_of_each_report_since_the_start():
    class R:
        def __init__(self, stem, v, start, ext="xlsx", notebook=False):
            self.stem, self.version, self.start, self.ext, self.modified = stem, v, pd.Timestamp(start), ext, None
            self.notebook = notebook
    recs = [R("IM_w1", 1, "2026-10-05"), R("IM_w1", 2, "2026-10-05"), R("IM_sep", 1, "2026-09-01"),
            R("IM_w1", 3, "2026-10-05", "pdf")]
    got = followup.latest_reports(recs, "2026-10-01")
    assert [(r.stem, r.version) for r in got] == [("IM_w1", 2)]
    # 28/10/2026: no start date (the period is chosen on the Follow-up page): every report, latest version
    every = followup.latest_reports(recs, None)
    assert sorted((r.stem, r.version) for r in every) == [("IM_sep", 1), ("IM_w1", 2)]
    # 03/11/2026: a notebook report has no review reasons - nothing to follow up on, left out
    with_nb = recs + [R("ECO_nb", 1, "2026-10-05", notebook=True)]
    assert sorted((r.stem, r.version) for r in followup.latest_reports(with_nb, None)) == \
           [("IM_sep", 1), ("IM_w1", 2)]


def test_items_in_the_period_of_some_banks():
    items = [item("a", paid="2026-10-08"), item("b", paid="2026-11-02"), item("c", bank="BOA")]
    assert [i["key"] for i in followup.in_period(items, "2026-10-01", "2026-10-31", ["IM"])] == ["a"]


def test_week_names_and_file_names():
    from pathlib import Path
    import engine
    from services import report_history
    p = engine.make_period("week", "2026-09-28")                 # 3 days in September, 4 in October
    name = engine.report_path(Path("."), p, "IM").name
    assert name == "IM_recon_summary_28-09-2026_to_04-10-2026 (week 1).xlsx"
    assert engine.week_name(p) == "Week 1 · October 2026"
    assert engine.week_number(pd.Timestamp("2026-09-28"), month="2026-09-01")[1] == 5   # in September's report
    assert report_history.parse_name(name)["label"] == p.label                         # still read by its dates
    assert report_history.parse_name("IM_recon_summary_28-09-2026_to_04-10-2026.xlsx")["label"] == p.label
    assert report_history.parse_name(name.replace(".xlsx", "_v2.pdf"))["version"] == 2


def test_a_pending_item_keeps_its_irembopay_status():
    # 17/11/2026: the Follow-up page filters the pending items by their IremboPay status in the report
    assert followup.status_of({"payment_status": "new"}) == "NEW"
    assert followup.status_of({"payment_status": "NEW", "review_status": "Pending notification (invoice expired)"}) \
        == "EXPIRED"                                       # reviewed: kept as NEW, the expiry is the note
    assert followup.status_of({"payment_status": None}) == "None"   # not in IremboPay's file / no invoice number


def test_an_item_keeps_the_bank_statements_channel(tmp_path):
    # 18/11/2026: the Follow-up table shows the channel on the bank statement (Ecobank: Source Channel)
    from types import SimpleNamespace
    row = {"Currency": "RWF", "Request Date": "2026-11-02", "Cba Ref No": "R1", "Amount": 5000,
           "invoice_number": "886", "Source Channel": "ECOBANKMOBILEAPP", "payment_status": "NEW"}
    path = tmp_path / "r.xlsx"
    with pd.ExcelWriter(path) as xw:
        pd.DataFrame([row]).to_excel(xw, sheet_name="Pending notification", index=False)
        pd.DataFrame([dict(row, invoice_number="887")]).to_excel(xw, sheet_name="Duplicate payment other channel",
                                                                 index=False)
    items = followup.items_from_report(path, SimpleNamespace(modified="2026-11-03", name="r.xlsx"), "ECO")
    assert [(i["type"], i["channel"]) for i in items] == [("Pending", "ECOBANKMOBILEAPP"),
                                                         ("Paid twice", "ECOBANKMOBILEAPP")]
    assert all(i["payment_type"] == "" for i in items)                  # not BPR


def test_a_bpr_item_shows_its_payment_type(tmp_path):
    # 23/11/2026: worked out from the report's columns, so a report made before the column existed shows it too
    from types import SimpleNamespace
    rows = [{"Currency": "RWF", "VALUE_DATE": "2026-11-13", "BANK_REFERENCE": r, "DESCRIPTION": d, "CREDIT": 500,
             "invoice_number": None, "found_in_irembopay": f, "payment_channel": c}
            for r, d, f, c in (("FT1", "SZABAFZRRNAL", False, None), ("FT2", "", True, "BANK_TRANSFER"),
                               ("FT3", "FTCM26218AW", False, None))]
    path = tmp_path / "r.xlsx"
    with pd.ExcelWriter(path) as xw:
        pd.DataFrame(rows).to_excel(xw, sheet_name="Pending notification", index=False)
        pd.DataFrame(columns=list(rows[0])).to_excel(xw, sheet_name="Duplicate payment other channel", index=False)
    items = followup.items_from_report(path, SimpleNamespace(modified="2026-11-16", name="r.xlsx"), "BPR")
    assert [(i["reference"], i["payment_type"]) for i in items] == [
        ("FT1", "Agent bill payment"), ("FT2", "Bank transfer"), ("FT3", "Transfer, not in IremboPay")]


def test_bpr_credits_that_are_not_bill_payments_are_checked_too(tmp_path):
    # 26/11/2026: the "Not a bill payment (BPR)" sheet: checked in the BPR portal; "Bill payment" -> a pending item
    from types import SimpleNamespace
    row = {"Currency": "RWF", "VALUE_DATE": "2026-10-29", "BANK_REFERENCE": "FT26302T5BYS", "DESCRIPTION": "",
           "CREDIT": 1200}
    path = tmp_path / "r.xlsx"
    with pd.ExcelWriter(path) as xw:
        pd.DataFrame([row]).to_excel(xw, sheet_name="Not a bill payment (BPR)", index=False)
    items = followup.items_from_report(path, SimpleNamespace(modified="2026-11-03", name="r.xlsx"), "BPR")
    assert [(i["type"], i["reference"], i["amount"]) for i in items] == [(followup.NOT_BILL, "FT26302T5BYS", 1200.0)]
    key = items[0]["key"]
    assert followup.with_bill_payments(items, {key: {"decision": "Confirmed transfer"}}) == items
    both = followup.with_bill_payments(items, {key: {"decision": "Bill payment"}})
    pending = [i for i in both if i["type"] == "Pending"]
    assert len(both) == 2 and pending[0]["key"] == "BPR|Pending||FT26302T5BYS|1200.00"
    assert followup.no_invoice(both, {key: {"decision": "Bill payment"}}) == pending


def item_bpr(key, ref, desc, inv=""):
    return dict(item(key, bank="BPR", inv=inv), reference=ref, description=desc)


def test_invoices_found_in_an_uploaded_file():
    items = [item_bpr("a", "FT1", "SZABAFTUXKJU"), item_bpr("b", "FT2", ""), item_bpr("c", "FT3", "SZX"),
             item_bpr("d", "FT4", "SZY"), item_bpr("e", "FT5", "SZZ", inv="886000000005")]
    # the "ask BPR" sheet filled in (title rows above it), BPR's own list (invoice, then the reference), conflicts
    asked = pd.DataFrame([["BPR bill payments with no invoice number", "", ""], ["Bank reference", "Description",
                          "Invoice number"], ["FT1", "SZABAFTUXKJU", "886000000001"], ["FT3", "SZX", "886000000003"],
                          ["FT4", "", "886000000004"], ["FT5", "SZZ", "886000000099"]])
    sql = pd.DataFrame([["886000000002", "FT2"], ["886000000009", "SZY"]])
    found = followup.find_invoices(items, {"c": {"decision": "Refunded"}}, {"Sheet1": asked, "SQL": sql}, "f.xlsx")
    assert found == {"a": {"invoice": "886000000001", "source": "f.xlsx"},
                     "b": {"invoice": "886000000002", "source": "f.xlsx"}}    # c decided, d two invoices, e has one
    seen = followup.with_found(items, {"a": {"invoice": "886000000001", "source": "f.xlsx", "by": "ann", "at": "x"}})
    assert seen[0]["invoice"] == "886000000001" and seen[0]["key"] == "a" and "f.xlsx" in seen[0]["found"]
    assert seen[1:] == items[1:]


def test_an_uploaded_csv_is_read_as_text():
    sheets = followup.read_list(b"invoice_number,provider_reference\n886302716630,SZABAFTUXKJU\n", "export.csv")
    found = followup.find_invoices([item_bpr("a", "FT1", "SZABAFTUXKJU")], {}, sheets, "export.csv")
    assert found["a"]["invoice"] == "886302716630"


def test_invoices_found_are_kept_on_drive_with_the_decisions():
    drive = FakeDrive()
    followup.save_found(drive, "root", {"a": {"invoice": "886000000001", "source": "f.xlsx"}}, "ann@irembo.com")
    followup.save_decisions(drive, "root", {"b": {"decision": "Refunded", "comment": ""}}, "bob@irembo.com")
    found = followup.load_found(drive, "root")
    assert found["a"]["invoice"] == "886000000001" and found["a"]["by"] == "ann@irembo.com"
    assert set(followup.load_decisions(drive, "root")[0]) == {"b"} and len(drive.files) == 2   # one file each


def test_the_sheet_to_ask_bpr_has_the_bill_payments_only(tmp_path):
    # 26/11/2026: a transfer that an older report listed as pending is not asked for; an invoice number in the
    # description (a branch payment) is the item's invoice, its key unchanged
    from types import SimpleNamespace
    rows = [{"Currency": "RWF", "VALUE_DATE": "2026-10-12", "BANK_REFERENCE": r, "DESCRIPTION": d, "CREDIT": 500,
             "invoice_number": None} for r, d in (("FT1", "SZABAFTUXKJU"), ("FT2", "20146551811"),
                                                  ("FT3", "FTCM26286YTIPXBYA"), ("TT4", "886284754415"), ("TT5", ""))]
    path = tmp_path / "r.xlsx"
    with pd.ExcelWriter(path) as xw:
        pd.DataFrame(rows).to_excel(xw, sheet_name="Pending notification", index=False)
    items = followup.items_from_report(path, SimpleNamespace(modified="2026-10-20", name="r.xlsx"), "BPR")
    branch = next(i for i in items if i["reference"] == "TT4")
    assert branch["invoice"] == "886284754415" and branch["key"] == "BPR|Pending||TT4|500.00"
    assert [i["reference"] for i in followup.to_ask(items, {})] == ["FT1", "FT2", "TT5"]      # empty: not known
    assert [i["reference"] for i in followup.to_ask(items, {items[0]["key"]: {"decision": "Refunded"}})] == ["FT2", "TT5"]


def test_a_pending_transfer_can_be_closed_and_leaves_the_sheet_to_ask_bpr():
    # 26/11/2026: IremboPay money paid by bank transfer (counted in Processed): nothing to follow up
    assert "Confirmed transfer" in followup.DECISIONS["Pending"]
    items = [item_bpr("a", "FT1", "SZABAFTUXKJU"), item_bpr("b", "TT2", "")]
    dec = {"b": {"decision": "Confirmed transfer"}}
    assert [i["key"] for i in followup.to_ask(items, dec)] == ["a"]
    assert followup.summary(items, dec)["resolved"] == 1


def test_a_pending_item_can_be_a_bill_payment_and_not_an_irembo_payment_is_no_longer_offered():
    # 07/12/2026: an agent bill payment IremboPay does not know the invoice of is closed as "Bill payment"
    assert "Bill payment" in followup.DECISIONS["Pending"]
    assert "Not an Irembo payment" not in followup.DECISIONS["Pending"]
    assert "Not an Irembo payment" in followup.RETIRED["Pending"]
    items = [item_bpr("a", "FT1", "SZABAFTUXKJU")]
    assert followup.summary(items, {"a": {"decision": "Bill payment"}})["resolved"] == 1


def test_a_bill_payment_with_no_invoice_stays_in_the_no_invoice_list():
    items = [item_bpr("a", "FT1", "SZABACUXS2UA"), item_bpr("b", "FT2", "SZABAFTUXKJU")]
    dec = {"a": {"decision": "Bill payment"}, "b": {"decision": "Refunded"}}
    assert [i["key"] for i in followup.no_invoice(items, dec)] == ["a"]
    assert [i["key"] for i in followup.to_ask(items, dec)] == ["a"]


def test_an_invoice_added_by_mistake_can_be_taken_back():
    # 08/12/2026: the invoice saved empty (latest wins): the item has no invoice again and is back in No invoice
    items = [item_bpr("a", "FT1", "SZABACUXS2UA")]
    files = [("x", {"invoices": {"a": {"invoice": "886000000001", "at": "2026-12-01 10:00:00"}}}, "1"),
             ("y", {"invoices": {"a": {"invoice": "", "source": "removed", "at": "2026-12-08 09:00:00"}}}, "2")]
    found = followup._merged(files)["invoices"]
    back = followup.with_found(items, found)
    assert back[0]["invoice"] == "" and "found" not in back[0]
    assert [i["key"] for i in followup.no_invoice(back, {})] == ["a"]
    assert followup.with_found(items, {"a": {"invoice": "886000000001"}})[0]["invoice"] == "886000000001"

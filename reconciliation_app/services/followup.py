"""
FOLLOW-UP: WHAT HAPPENED TO THE PENDING AND PAID-TWICE ITEMS AFTER THE REPORT (decided 22/10/2026)
=================================================================================================
A saved report is a snapshot: its Pending notification and Duplicate payment sheets list the items still to follow up
on the day it was made. Afterwards the team records what finally happened to each item; the report itself never
changes. The decisions are kept on Google Drive, next to the reports ("Follow-up decisions.json" at the top of
Reconciliation Reports), so everyone sees the same; anyone using the app can record them.

    items_from_report(path, record)   the open items of one saved Excel report
    collect(...)                      the items of every report since the start date (Settings), each item once
    load_decisions / save_decisions   the shared decisions on Drive
    load_published / publish          what the dashboard's "Latest" figures use (Update the dashboard, 24/11/2026)
    summary(...)                      open / resolved / amounts / oldest, for the page and the dashboard
    reminder_text(...)                the Slack reminder: the items open for more than N days

Decisions: a pending item (paid at the bank, IremboPay still NEW) -> Received later · Refunded · Bill payment
(07/12/2026, was Not an Irembo payment); a paid-twice item -> Refunded · Kept / used for another invoice · Bank error
reversed. "Received later"
is added to the dashboard's notified money in its "Latest" figures once someone clicks "Update the dashboard" on the
Follow-up page (24/11/2026); a saved report is never changed. 02/12/2026: a report made AFTER the follow-up uses its
decisions and invoices found for the payments still pending (engine.with_followup, sheet "Follow-up applied").

26/11/2026 (BPR):
    - The credits of the "Not a bill payment (BPR)" sheet are items too ("Not a bill payment?"), checked in the BPR
      portal: Confirmed transfer (closed, nothing changes) or Bill payment (it comes back as a Pending item with no
      invoice, followed up like the others).
    - A pending item can be a "Confirmed transfer" too: IremboPay money (counted in Processed) paid by bank transfer,
      with no invoice to follow up (a report made before 23/11/2026 listed those as pending).
    - A pending item with no invoice number gets its invoice from a file someone uploads (the "ask BPR" sheet filled
      in, a statement with an invoice list on another sheet, an IremboPay export): find_invoices / save_found. The
      invoices found are kept in the same file on Drive; the item's key does not change, so its decision stays.
"""
from __future__ import annotations

import io
import json
import pickle
import re
import uuid
from datetime import datetime
from pathlib import Path

import pandas as pd

import engine

STORE_NAME = "Follow-up decisions.json"
NOT_BILL = "Not a bill payment?"
DECISIONS = {"Pending": ["Received later", "Refunded", "Bill payment", "Confirmed transfer",
                         "Failed on both sides"],
             "Paid twice": ["Refunded", "Kept / used for another invoice", "Bank error reversed"],
             NOT_BILL: ["Confirmed transfer", "Bill payment"]}
# 07/12/2026: "Not an Irembo payment" is no longer offered for a pending item (replaced by "Bill payment": IremboPay
# money paid as a bill payment, e.g. an agent payment with an invoice IremboPay does not know); one saved before stays
RETIRED = {"Pending": ["Not an Irembo payment"]}
# 02/12/2026: the Comment of a decision is chosen from the channels a payment can come through; a pending payment
# "Received later" through another bank is moved to that bank in the Dashboard's Latest figures (published)
OTHER_CHANNELS = ["Through MoMo channel", "Through another channel"]


def paid_through_options() -> list:
    """The Comment's choices: "Through BK channel" for every bank of the app, then MoMo and another channel."""
    return [f"Through {engine.bank_name(c)} channel" for c in engine.BANKS] + OTHER_CHANNELS


def bank_of_comment(comment: str):
    """The bank code a Comment names: "Through BK channel" (or "BK", saved before 02/12/2026) -> "BK"; None for MoMo,
    another channel or a free text."""
    names = {engine.bank_name(c): c for c in engine.BANKS}
    text = _text(comment)
    m = re.fullmatch(r"Through (.+) channel", text)
    return names.get(m.group(1) if m else text)


def bank_now(item: dict, decisions: dict) -> str:
    """02/12/2026: the bank an item counts in: the bank of its Comment when it was received later through another
    bank (as the Dashboard's Latest figures do), else the bank that had it."""
    d = decisions.get(item["key"], {})
    to = bank_of_comment(d.get("comment", "")) if d.get("decision") == "Received later" else None
    return to if to and to != item["bank"] else item["bank"]


INVOICE_RE = re.compile(r"8\d{11}")                  # an IremboPay invoice number: 12 digits, the first one 8


SHEETS = {"Pending notification": "Pending", "Duplicate payment other channel": "Paid twice",
          "Not a bill payment (BPR)": NOT_BILL}
CACHE_VERSION = 7                     # 2 (17/11/2026): each item keeps its IremboPay status; 3 (18/11): its channel;
                                      # 4 (23/11): BPR, the payment type; 5 (26/11): the description, NOT_BILL items;
                                      # 6: an invoice number in the description is the invoice; 7 (07/12/2026):
                                      # BPR, a DOC ID that is not an invoice number is none


def _text(v) -> str:
    return "" if v is None or (isinstance(v, float) and pd.isna(v)) or str(v).strip().lower() in ("nan", "none", "nat") \
        else str(v).strip()


def items_from_report(path: Path, record, bank_code: str) -> list:
    """[{key, bank, type, invoice, reference, amount, currency, paid_on, merchant, provider, status, channel,
    payment_type, description, report, reported}] of one saved Excel report: the rows of its Pending notification and
    Duplicate payment sheets (and BPR's Not a bill payment sheet, 26/11/2026). channel (18/11/2026): the bank
    statement's channel of the credit (the bank's channel(), as in the review). payment_type (23/11/2026, BPR): agent /
    internet banking bill payment, branch payment, bank transfer, transfer not in IremboPay; "" for other banks."""
    bank = engine.get_bank(bank_code)
    c = bank.COLUMNS
    try:
        book = pd.ExcelFile(path, engine=engine.EXCEL_ENGINE)
        sheets = {s: book.parse(s, dtype={"invoice_number": str}) for s in SHEETS if s in book.sheet_names}
    except Exception:                                   # not readable: nothing to follow up
        return []
    reported = pd.Timestamp(record.modified) if record.modified is not None else pd.Timestamp.now()
    if reported.tzinfo is not None:
        reported = reported.tz_localize(None)
    out = []
    for sheet, kind in SHEETS.items():
        df = sheets.get(sheet)
        if df is None or df.empty:
            continue
        try:
            channels = bank.channel(df).astype(str) if hasattr(bank, "channel") else pd.Series("", index=df.index)
        except Exception:                               # a report without the statement column it needs
            channels = pd.Series("", index=df.index)
        try:
            types = bank.payment_type(df) if hasattr(bank, "payment_type") else pd.Series("", index=df.index)
        except Exception:
            types = pd.Series("", index=df.index)
        for n, r in df.iterrows():
            inv, ref = _text(r.get("invoice_number")), _text(r.get(c["reference"])) if c.get("reference") else ""
            if bank.CODE == "BPR" and not INVOICE_RE.fullmatch(inv):     # as banks/bpr.py now reads the DOC ID
                inv = ""
            amount = pd.to_numeric(r.get(c["amount"]), errors="coerce")
            amount = 0.0 if pd.isna(amount) else float(amount)
            paid_on = pd.to_datetime(r.get(c["payment_date"]), errors="coerce")
            desc = _text(r.get(c["description"])) if c.get("description") else ""
            # 26/11/2026: a description that is an invoice number (a BPR branch payment) is the item's invoice; the key
            # stays as it was, so its decision is kept
            out.append({"key": f"{bank.CODE}|{kind}|{inv}|{ref}|{amount:.2f}", "bank": bank.CODE, "type": kind,
                        "invoice": inv or (desc if re.fullmatch(r"8\d{11}", desc) else ""), "reference": ref,
                        "amount": amount,
                        "currency": _text(r.get("Currency")) or bank.CURRENCIES[0],
                        "paid_on": None if pd.isna(paid_on) else pd.Timestamp(paid_on).normalize(),
                        "merchant": _text(r.get("name")), "provider": _text(r.get("payment_provider")),
                        "status": status_of(r), "channel": _text(channels.get(n)),
                        "payment_type": _text(types.get(n)),
                        "description": desc,
                        "report": record.name, "reported": reported.normalize()})
    return out


def with_bill_payments(items: list, decisions: dict) -> list:
    """26/11/2026: a "Not a bill payment?" item marked "Bill payment" (checked in the BPR portal) is also a Pending
    item with no invoice, followed up like the others."""
    out, keys = list(items), {i["key"] for i in items}
    for i in items:
        if i["type"] == NOT_BILL and decisions.get(i["key"], {}).get("decision") == "Bill payment":
            key = f"{i['bank']}|Pending|{i['invoice']}|{i['reference']}|{i['amount']:.2f}"
            if key not in keys:
                out.append({**i, "key": key, "type": "Pending", "status": "None",
                            "payment_type": "Bill payment (checked in the BPR portal)"})
    return sorted(out, key=lambda i: (i["reported"], i["bank"], i["type"], i["invoice"]))


def with_found(items: list, found: dict) -> list:
    """The items with no invoice number that got one from an uploaded file (save_found); "found" says from where.
    08/12/2026: an empty invoice = one taken back (a mistake): the item has none again."""
    out = []
    for i in items:
        f = found.get(i["key"]) if not i["invoice"] else None
        f = f if f and f.get("invoice") else None
        out.append({**i, "invoice": f["invoice"], "found": f"{f.get('source', '')} · {f.get('by', '')} {f.get('at', '')}"}
                   if f else i)
    return out


def no_invoice(items: list, decisions: dict, bank: str | None = None) -> list:
    """The pending items with no invoice number (of one bank, or all): still open, or decided "Bill payment" (its
    invoice is still to find, 07/12/2026)."""
    return [i for i in items if i["type"] == "Pending" and not i["invoice"] and (bank is None or i["bank"] == bank)
            and decisions.get(i["key"], {}).get("decision", "") in ("", "Bill payment")]


def to_ask(items: list, decisions: dict, bank_code: str = "BPR") -> list:
    """The items to ask the bank for an invoice: open, no invoice number, and bill payments by the bank's rule (a
    transfer that a report made before 23/11/2026 still listed as pending is left out). An empty description is kept:
    it can be a bill payment (FT26302T5BYS, checked in the BPR portal); a decision takes it off the sheet."""
    rows = no_invoice(items, decisions, bank_code)
    bank = engine.get_bank(bank_code)
    if rows and hasattr(bank, "bill_payment"):
        desc = [i.get("description", "") for i in rows]
        bill = bank.bill_payment(pd.DataFrame({"DESCRIPTION": desc}))
        rows = [i for i, b, d in zip(rows, bill, desc) if b == "yes" or not d]
    return rows


def read_list(content: bytes, name: str) -> dict:
    """Every sheet of an uploaded .xlsx / .xls / .csv file, each cell as text."""
    if name.lower().endswith(".csv"):
        return {name: pd.read_csv(io.BytesIO(content), dtype=str, header=None, keep_default_na=False,
                                  on_bad_lines="skip")}
    return pd.read_excel(io.BytesIO(content), sheet_name=None, dtype=str, header=None)


def find_invoices(items: list, decisions: dict, sheets: dict, source: str) -> dict:
    """26/11/2026: the invoices of the open pending items with no invoice number, found in an uploaded file. A row with
    one invoice number (12 digits starting with 8) and the item's bank reference or description gives the item that
    invoice; a reference found with two different invoices is not used. -> {item key: {"invoice", "source"}}"""
    wanted = {}
    for i in no_invoice(items, decisions):
        for t in {i["reference"], i.get("description", "")} - {""}:
            wanted.setdefault(t, []).append(i["key"])
    seen = {}
    for sheet in sheets.values():
        for row in sheet.fillna("").astype(str).itertuples(index=False):
            cells = [re.sub(r"\.0$", "", c.strip()) for c in row if c.strip()]
            invs = {c for c in cells if re.fullmatch(r"8\d{11}", c)}
            if len(invs) != 1:
                continue
            for c in cells:
                if c in wanted:
                    for k in wanted[c]:
                        seen.setdefault(k, set()).update(invs)
    return {k: {"invoice": next(iter(v)), "source": source} for k, v in seen.items() if len(v) == 1}


def status_of(row) -> str:
    """The item's IremboPay status in the report (17/11/2026): its payment_status (NEW, EXPIRED, ...); EXPIRED when
    the review found the invoice expired (it is then kept as NEW with that note); "None" when IremboPay has none
    (not in IremboPay's file, or no invoice number)."""
    if "expired" in _text(row.get("review_status")).lower():
        return "EXPIRED"
    return _text(row.get("payment_status")).upper() or "None"


def latest_reports(records: list, start) -> list:
    """The saved Excel reports whose period starts on or after `start` (None: every report), the latest version of
    each. A report the reconciliation notebooks made is left out: it has no review reasons, so nothing to follow up
    on (CLAUDE.md)."""
    latest = {}
    for r in records:
        if r.ext != "xlsx" or getattr(r, "notebook", False) or (start is not None and pd.Timestamp(r.start) < pd.Timestamp(start)):
            continue
        if r.stem not in latest or r.version > latest[r.stem].version:
            latest[r.stem] = r
    return list(latest.values())


def collect(records: list, start: pd.Timestamp, read) -> list:
    """The items of every saved Excel report whose period starts on or after `start` (Settings), the latest version
    of each report; an item found in several reports (a week and its month) is listed once, from the latest report.
    read(record) -> its items (downloaded and cached by the caller)."""
    items = {}
    for r in sorted(latest_reports(records, start), key=lambda r: pd.Timestamp(r.modified) if r.modified is not None else pd.Timestamp(0)):
        for it in read(r):
            items[it["key"]] = it                       # a later report replaces the same item from an earlier one
    return sorted(items.values(), key=lambda i: (i["reported"], i["bank"], i["type"], i["invoice"]))


# ---- the items of each report, kept on this computer (like the dashboard's figures) --------------------------------
def cache_load(path: Path) -> dict:
    try:
        with open(path, "rb") as fh:
            saved = pickle.load(fh)
        return saved["items"] if saved.get("version") == CACHE_VERSION else {}
    except Exception:
        return {}


def cache_save(path: Path, entries: dict, keep=None) -> None:
    data = cache_load(path)
    data.update(entries)
    if keep is not None:
        data = {k: v for k, v in data.items() if k in set(keep)}
    # 02/11/2026: a name of its own (uuid): two saves at the same time never write into the same file
    tmp = path.with_name(f".{path.name}.{uuid.uuid4().hex[:8]}.tmp")
    try:
        path.parent.mkdir(parents=True, exist_ok=True)
        with open(tmp, "wb") as fh:
            pickle.dump({"version": CACHE_VERSION, "items": data}, fh)
        tmp.replace(path)
    except Exception:                            # not saved: read from Drive again next time
        tmp.unlink(missing_ok=True)


# ---- the decisions, shared on Google Drive -------------------------------------------------------------------------
# ---- the decisions on Drive (27/11/2026: one file per person) ------------------------------------------------------
# Google lets the app change only the files it created for the person signed in (Drive scope drive.file), so one shared
# file could be saved by its creator only. Each person now saves to their own file, "Follow-up decisions - <email>.json"
# in the same folder; everyone reads every "Follow-up decisions…" file (the old shared one too) and puts them together:
# for each item the latest decision wins (by its time), a decision taken back is kept as an empty one with its time,
# the dashboard's update is the latest one, and each person's file keeps their name (shown in "Decided by").
PREFIX = "Follow-up decisions"
FAILED_BOTH = "Failed on both sides"       # 30/11/2026: no money arrived; once published, off the dashboard's Latest
AT = "%Y-%m-%d %H:%M:%S"                     # the time saved with each change (to the second: the latest one wins)


def own_name(who: str) -> str:
    """The file of one person: "Follow-up decisions - ann@irembo.com.json"."""
    safe = re.sub(r"[^0-9A-Za-z@._+-]", "_", who or "unknown")
    return f"{PREFIX} - {safe}.json"


def _files(client, root_id: str) -> list:
    """[(name, data, file id)] of every decisions file in the folder: the old shared one first, then one per person."""
    hits = [f for f in client.list_children(root_id) if f.name == STORE_NAME
            or (f.name.startswith(PREFIX + " - ") and f.name.endswith(".json"))]
    hits.sort(key=lambda f: (f.name != STORE_NAME, f.name))
    out = []
    for f in hits:
        try:
            data = json.loads(client.download(f.id).decode("utf-8"))
        except (ValueError, UnicodeDecodeError):
            data = {}
        out.append((f.name, data if isinstance(data, dict) else {}, f.id))
    return out


def _latest(files: list, part: str) -> dict:
    """{key: entry} of one part ("decisions" or "invoices") of every file: for each key the entry saved last."""
    out = {}
    for _, data, _ in files:
        for key, entry in (data.get(part) or {}).items():
            if isinstance(entry, dict) and (key not in out or str(entry.get("at", "")) >= str(out[key].get("at", ""))):
                out[key] = entry
    return out


def _merged(files: list) -> dict:
    """What everyone sees: {"decisions" (taken back ones left out), "invoices", "dashboard", "names"}."""
    board = {}
    for _, d, _ in files:                       # the latest update (on a tie, the file read last: the one just saved)
        if isinstance(d.get("dashboard"), dict) and str(d["dashboard"].get("at", "")) >= str(board.get("at", "")):
            board = d["dashboard"]
    names = {d.get("owner"): d.get("name") for _, d, _ in files if d.get("owner") and d.get("name")}
    return {"decisions": {k: v for k, v in _latest(files, "decisions").items() if v.get("decision")},
            "invoices": _latest(files, "invoices"),
            "dashboard": board,
            "names": names}


def _read(client, root_id: str) -> tuple:
    """(what everyone sees, every file) - see _merged."""
    files = _files(client, root_id)
    return _merged(files), files


def _save_own(client, root_id: str, files: list, who: str, name: str, change) -> dict:
    """Change this person's own file (made the first time) and return what everyone sees afterwards."""
    mine = own_name(who)
    own = next(((n, d, fid) for n, d, fid in files if n == mine), (mine, {}, None))
    data = dict(own[1])
    change(data)
    data["owner"] = who or "unknown"
    if name:
        data["name"] = name
    body = json.dumps({**data, "version": 2}, indent=1, ensure_ascii=False).encode("utf-8")
    client.upload(root_id, mine, body, "application/json", replace_id=own[2])
    files = [f for f in files if f[0] != mine] + [(mine, data, own[2])]
    return _merged(files)


def load_decisions(client, root_id: str) -> tuple:
    """({item key: {decision, comment, by, at}} of everyone, the number of decisions files read)."""
    merged, files = _read(client, root_id)
    return merged["decisions"], len(files)


def load_all(client, root_id: str) -> dict:
    """27/11/2026: everything the Follow-up page needs, every file read once: {"decisions", "invoices", "dashboard",
    "names"} (see _merged)."""
    return _read(client, root_id)[0]


def load_names(client, root_id: str) -> dict:
    """27/11/2026: {e-mail: name} of the people who saved in the follow-up (for "Decided by")."""
    return _read(client, root_id)[0]["names"]


def load_found(client, root_id: str) -> dict:
    """26/11/2026: {item key: {invoice, source, by, at}}: the invoices found for items that had none."""
    return _read(client, root_id)[0]["invoices"]


def save_found(client, root_id: str, found: dict, who: str, name: str = "") -> dict:
    """Add the invoices found ({key: {"invoice", "source"}}) to this person's file. Returns everyone's."""
    _, files = _read(client, root_id)
    now = datetime.now().strftime(AT)

    def change(data):
        data["invoices"] = {**(data.get("invoices") or {}), **{
            key: {"invoice": f["invoice"], "source": f.get("source", ""), "by": who or "unknown", "at": now}
            for key, f in found.items()}}
    return _save_own(client, root_id, files, who, name, change)["invoices"]


def load_published(client, root_id: str) -> dict:
    """24/11/2026: what the dashboard's "Latest" figures use: {"at", "by", "keys": [items received later]} as of the
    last "Update the dashboard" on the Follow-up page (whoever clicked it); {} when it was never done."""
    return dict(_read(client, root_id)[0]["dashboard"])


def publish(client, root_id: str, who: str, scope=None, name: str = "") -> dict:
    """24/11/2026: "Update the dashboard": the items marked "Received later" now (everyone's latest decisions) are
    the ones the dashboard's "Latest" figures add; a decision saved afterwards waits for the next update.
    scope: the keys of the items shown on the Follow-up page (the period and bank chosen): only they are updated,
    the dashboard keeps what it had for the others. None: every item."""
    merged, files = _read(client, root_id)

    def as_of(decision, field):
        now = {k for k, d in merged["decisions"].items() if d.get("decision") == decision}
        kept = set(merged["dashboard"].get(field) or [])
        return sorted(now if scope is None else (kept - set(scope)) | (now & set(scope)))
    # 30/11/2026: also the items "Failed on both sides" (no money arrived: taken off processed and pending)
    board = {"at": datetime.now().strftime(AT), "by": who or "unknown", "keys": as_of("Received later", "keys"),
             "failed": as_of(FAILED_BOTH, "failed")}
    # 02/12/2026: the received-later items whose Comment names a bank: {key: bank code} (moved there in Latest when
    # it is another bank than the one that received the money)
    now_moved = {k: bank_of_comment(d.get("comment", "")) for k, d in merged["decisions"].items()
                 if d.get("decision") == "Received later" and bank_of_comment(d.get("comment", ""))}
    kept = dict(merged["dashboard"].get("moved") or {})
    moved = now_moved if scope is None else {**{k: v for k, v in kept.items() if k not in set(scope)},
                                             **{k: v for k, v in now_moved.items() if k in set(scope)}}
    board["moved"] = {k: v for k, v in moved.items() if k in set(board["keys"])}
    _save_own(client, root_id, files, who, name, lambda data: data.__setitem__("dashboard", board))
    return board


def save_decisions(client, root_id: str, changes: dict, who: str, name: str = "") -> dict:
    """Write the changes ({key: {"decision", "comment"}}) in this person's file (everyone's are read again just
    before, so a decision saved meanwhile by someone else is kept). An empty decision takes the item's decision back
    (kept as an empty decision with its time, so an older one in someone else's file does not come back).
    Returns everyone's decisions."""
    _, files = _read(client, root_id)
    now = datetime.now().strftime(AT)

    def change(data):
        current = dict(data.get("decisions") or {})
        for key, ch in changes.items():
            current[key] = {"decision": ch.get("decision") or "", "comment": ch.get("comment", "") if ch.get("decision")
                            else "", "by": who or "unknown", "at": now}
        data["decisions"] = current
    return _save_own(client, root_id, files, who, name, change)["decisions"]


def decided_by(entry: dict, names: dict) -> str:
    """27/11/2026: "Dianah Teta · 2/03/26": the name (the part before @ until that person has saved once with this
    version) and the day of the decision."""
    if not entry:
        return ""
    who = str(entry.get("by", ""))
    name = names.get(who) or who.split("@")[0]
    at = pd.to_datetime(entry.get("at"), errors="coerce")
    return f"{name} · {at.day}/{at:%m/%y}" if not pd.isna(at) else name


# ---- figures --------------------------------------------------------------------------------------------------------
def days_open(item: dict, today=None) -> int:
    """Days since the report that listed the item was made."""
    today = pd.Timestamp(today if today is not None else pd.Timestamp.now()).normalize()
    return max(0, int((today - pd.Timestamp(item["reported"]).normalize()).days))


def summary(items: list, decisions: dict, today=None, days: int = 7) -> dict:
    """{"total", "resolved", "open", "overdue", "open_amount": {currency: amount}, "overdue_amount", "oldest",
    "received_later", "by_type": {type: (open, total)}}."""
    open_items = [i for i in items if not decisions.get(i["key"], {}).get("decision")]
    overdue = [i for i in open_items if days_open(i, today) > days]
    amount = lambda rows: {c: sum(i["amount"] for i in rows if i["currency"] == c)
                           for c in sorted({i["currency"] for i in rows}, key=lambda c: (c != "RWF", c))}
    return {"total": len(items), "resolved": len(items) - len(open_items), "open": len(open_items),
            "overdue": len(overdue), "open_amount": amount(open_items), "overdue_amount": amount(overdue),
            "oldest": max((days_open(i, today) for i in open_items), default=0),
            "received_later": sum(1 for i in items if i["type"] == "Pending"
                                  and decisions.get(i["key"], {}).get("decision") == "Received later"),
            "by_type": {t: (sum(1 for i in open_items if i["type"] == t), sum(1 for i in items if i["type"] == t))
                        for t in DECISIONS}}


def in_period(items: list, start, end, banks=None) -> list:
    """The items paid between start and end (both included), of some banks (None = all)."""
    start, end = pd.Timestamp(start), pd.Timestamp(end)
    return [i for i in items if i["paid_on"] is not None and start <= i["paid_on"] <= end
            and (banks is None or i["bank"] in banks)]


def money(amounts: dict) -> str:
    return " · ".join(f"{c} {v:,.0f}" for c, v in amounts.items() if v) or "–"


def reminder_text(items: list, decisions: dict, days: int = 7, today=None) -> str:
    """The Slack reminder: the items still open for more than `days` days (each listed), or that none is."""
    s = summary(items, decisions, today, days)
    over = [i for i in items if not decisions.get(i["key"], {}).get("decision") and days_open(i, today) > days]
    if not over:
        return (f"✅ Follow-up: no item open for more than {days} days "
                f"({s['open']} open, {s['resolved']} of {s['total']} resolved).")
    lines = [f"⚠️ {len(over)} item{'s' if len(over) != 1 else ''} open for more than {days} days: "
             f"{money(s['overdue_amount'])}", ""]
    for i in sorted(over, key=lambda i: -days_open(i, today))[:15]:
        name = engine.bank_name(i["bank"])
        lines.append(f"• {name} · {i['type']} · invoice {i['invoice'] or 'none'} · {i['currency']} {i['amount']:,.0f}"
                     f" · open {days_open(i, today)} days")
    if len(over) > 15:
        lines.append(f"… and {len(over) - 15} more (Follow-up page)")
    lines += ["", f"Follow-up: {s['resolved']} of {s['total']} resolved · {s['open']} still open."]
    return "\n".join(lines)

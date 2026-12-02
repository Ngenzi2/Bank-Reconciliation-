"""
CARD PAYMENTS (30/11/2026)
==========================
The card payments reconciled like a bank: the card gateways' exports play the part of the bank statement, and the
IremboPay card export is the payment file. Every card payment the gateway CHARGED is one "statement row"; it is matched
with IremboPay by its invoice number, exactly as a bank credit is. The reading of the exports (which gateway, Kigali
time, the error in plain words) is services/cards.py, shared with the Card payments page.

The gateway exports (.csv, several at once, each recognised by its column titles)
    - CyberSource Transaction Search (BK: bokc00052, bokc00053)   - CyberSource Secure Acceptance (irembo1)
    - MPGS transactions, or MPGS orders (one row per order, its final status) (BK: BOK000181, BOK000182)

What counts
    Processed            a card payment charged by a gateway in the period (a charge reversed by the gateway, e.g. its
                         fraud rules, is not counted); each invoice once
    Received             charged, and paid in IremboPay through the card (payment_provider ONLINE_CARD)
    Pending              charged, but the invoice is not paid in IremboPay (NEW)
    Paid twice           charged, and paid in IremboPay through another channel
    Charged twice        a second charge of the same invoice goes to Exception Resolution ("credited more than once")
    Failed card tries, the decline reasons, the reversed charges and the IremboPay card payments no gateway charged are
    sheets of the report (they are not money).

CONTENTS
    1. Identity     2. Columns     3. Files     4. Reading an export     5. SLA     6. Calculations     7. Extra sheets
"""
import io

import numpy as np

import pandas as pd


# =====================================================================================================================
# 1. IDENTITY
# =====================================================================================================================
CODE = "CARD"
NAME = "Cards"
FULL_NAME = "Card payments"
PROVIDER = "ONLINE_CARD"                 # payment_provider of a card payment in the IremboPay file
CURRENCIES = ["RWF", "USD"]
FILE_TYPES = ["csv"]
STATEMENT_SHEET = "Gateway charges"
DETAILS_SHEET = "Matched details"
IREMBOPAY_SHEET = "Payment details"
COMPLETED_STATUSES = {"SETTLED", "PAID", "PAYOUT_INITIATED"}
PENDING_STATUSES = {"NEW"}

# the gateway accounts and what they are (step 3 says which ones were added)
ACCOUNTS = {"bokc00052": "CyberSource", "bokc00053": "CyberSource", "BOK000181": "MPGS", "BOK000182": "MPGS"}
GATEWAYS = ["CyberSource", "MPGS"]
# 01/12/2026: other CyberSource merchant IDs of IremboPay; known by name but not expected in every report
OTHER_ACCOUNTS = {"rw_irembo_3ds": "CyberSource", "irembo1": "CyberSource"}


def gateway_of(account) -> str:
    """'CyberSource' / 'MPGS' for a known gateway account; 'Gateway' when the account is not known."""
    return ACCOUNTS.get(account) or OTHER_ACCOUNTS.get(account) or "Gateway"


# =====================================================================================================================
# 2. COLUMNS of the "statement" (the gateway charges)
# =====================================================================================================================
COLUMNS = {
    "posted_date": None,                 # a charge has one time only
    "payment_date": "Charged at",        # the charge, Kigali time: the period and the SLA
    "description": "Description",
    "reference": "Gateway reference",    # CyberSource Request ID / MPGS SESSION... = IremboPay provider_reference
    "amount": "Amount",
}
DETAIL_COLUMNS = ["Gateway", "Account", "Card"]
DATETIME_COLUMNS = ["Charged at"]
DUPLICATE_KEY = ["Gateway", "Account", "Gateway reference", "Status", "Charged at", "Invoice"]


# =====================================================================================================================
# 3. FILES
# =====================================================================================================================
ONE_FILE_PER_CURRENCY = False            # one export holds every currency
MONDAY_AFTER_WEEKEND = False             # a gateway export has the exact time of every charge: no next-day file
DAY_BEFORE_CURRENCIES = []
MISSING_DAYS_BLOCK = False
MISSING_DAYS_NOTE = False
REVERSE_CHECK = True                     # step 3: IremboPay card payments that no gateway file charged
PAYMENT_OPTIONAL_COLUMNS = ["created_at"]   # 30/11/2026: some card exports have no created_at (paid_at is used)
SEPARATE_CREDITED_AGAIN = True           # step 5: the second charge of an invoice in its own table
COUNTED_CREDIT_COLUMN = "Counted charge" # a second charge shows the gateway reference of the charge counted
FRONT_COLUMNS = ["Counted charge"]
SLA_UNIT = "minutes"                     # IremboPay records a card payment within seconds of the charge
SLA_DEFAULT = 5
SLA_MAX = 60
SLA_DIFF_COLUMN = "sla_minutes_difference"


# =====================================================================================================================
# 4. READING AN EXPORT
# =====================================================================================================================
STATEMENT_COLS = ["Charged at", "Gateway", "Account", "Invoice", "Amount", "Currency", "Card", "Status", "Error",
                  "Reason code", "Gateway reference", "Description"]


def read_statement(content: bytes, name: str, excel_engine=None):
    """Return (rows, other_credits, info): every attempt of one gateway export (charged, failed, reversed, 3-D Secure
    steps), one row each. info: the accounts in the file and the first / last day of its attempts."""
    from services import cards
    try:
        df = pd.read_csv(io.BytesIO(content) if isinstance(content, (bytes, bytearray)) else content, dtype=str)
    except Exception:
        raise ValueError(f"{name}: this file cannot be read as a CSV gateway export.") from None
    if not cards.kind_of(df):
        raise ValueError(f"{name}: this is not a CyberSource or MPGS export (its column titles are not recognised).")
    att = cards.read_gateway(df)
    att = att[att.status.ne("Ignore") & att.time.notna()]
    if att.empty:
        raise ValueError(f"{name}: no card payment with a date was found in this export.")
    rows = pd.DataFrame({
        "Charged at": att.time, "Gateway": att.gateway, "Account": att.account, "Invoice": att.invoice,
        "Amount": att.amount, "Currency": att.currency.fillna(""), "Card": att.card, "Status": att.status,
        "Error": att.error, "Reason code": att.code, "Gateway reference": att.reference})
    rows["Description"] = rows["Gateway"] + " " + rows["Account"].fillna("") + " · " + rows["Status"]
    accounts = sorted(set(rows["Account"].dropna()))
    days = rows["Charged at"].dt.normalize()
    info = {"currency": "", "date_from": None, "date_to": None, "first": days.min(), "last": days.max(),
            "balances": {"account": ", ".join(accounts), "accounts": accounts,
                         "gateways": sorted(set(rows["Gateway"]))}}
    return rows[STATEMENT_COLS].reset_index(drop=True), 0, info


def clean_statement(statement: pd.DataFrame) -> pd.DataFrame:
    """Typed columns + the invoice number."""
    s = statement.copy()
    s["invoice_number"] = s["Invoice"].astype(str).str.strip().where(s["Invoice"].notna())
    s["Amount"] = pd.to_numeric(s["Amount"], errors="coerce")
    s["Charged at"] = pd.to_datetime(s["Charged at"], errors="coerce")
    return s


def one_row_per_invoice(rows: pd.DataFrame, payments: pd.DataFrame) -> pd.DataFrame:
    """The charges only (the failed tries are kept apart for the extra sheets): every "Charged" attempt, less the
    charges the gateway reversed (one reversal cancels the latest charge of its invoice)."""
    charged = rows[rows["Status"].eq("Charged")].sort_values("Charged at", kind="stable")
    reversed_n = rows[rows["Status"].eq("Reversed")].groupby("invoice_number").size()
    drop = []
    for invoice, n in reversed_n.items():
        drop += list(charged.index[charged["invoice_number"].eq(invoice)][-int(n):])
    return charged.drop(index=drop)


def channel(rows: pd.DataFrame) -> pd.Series:
    """The gateway and account of a charge, shown in the review."""
    return rows["Gateway"].fillna("") + " " + rows["Account"].fillna("")


# =====================================================================================================================
# 5. SLA: IremboPay's paid_at against the charge (minutes; Settings)
# =====================================================================================================================
def sla(rows: pd.DataFrame, sla_minutes: int):
    """(minutes between the charge and paid_at, SLA status). Only card payments are checked; a review decision
    (sla_override) wins."""
    diff = (rows["paid_at"] - rows["Charged at"]).dt.total_seconds() / 60
    status = pd.Series("Cannot check", index=rows.index, dtype=object)
    known = diff.notna()
    within = np.floor(diff.abs()) <= sla_minutes          # whole minutes: 0 = in the same minute as the charge
    status[known & within] = "On time"
    status[known & ~within] = "SLA violated"
    override = rows["sla_override"].ne("") & rows["payment_provider"].eq(PROVIDER)
    status[override] = rows.loc[override, "sla_override"]
    status[~rows["payment_provider"].eq(PROVIDER)] = "Not processed"
    return diff.round(1), status


# =====================================================================================================================
# 6. CALCULATIONS
# =====================================================================================================================
def received(rows: pd.DataFrame) -> pd.Series:
    """Notification received: in IremboPay, paid through the card."""
    import engine
    return engine.paid_through(rows, PROVIDER)


def pending(rows: pd.DataFrame) -> pd.Series:
    """Pending notification: charged, but the invoice is not paid in IremboPay."""
    import engine
    return engine.not_paid(rows, PENDING_STATUSES)


def duplicate(rows: pd.DataFrame) -> pd.Series:
    """Paid twice: charged by the card, and paid in IremboPay through another channel."""
    import engine
    return engine.paid_elsewhere(rows, PROVIDER)


MATCH_MINUTES = 10                       # 02/12/2026 (notebook): IremboPay records a card payment 1-5 s after the charge


def matched_try(group: pd.DataFrame):
    """02/12/2026 (from the notebook): the charge IremboPay recorded, when its reference cannot say it (MPGS: the
    Transaction ID is never IremboPay's SESSION... reference): the same amount, and paid_at at most MATCH_MINUTES
    after the charge - the closest one. None when no charge fits (the earliest is then counted)."""
    if "paid_at" not in group:
        return None
    paid = pd.to_datetime(group["paid_at"], errors="coerce")
    gap = (paid - pd.to_datetime(group["Charged at"], errors="coerce")).dt.total_seconds() / 60
    same = pd.Series(True, index=group.index)
    if "amount" in group:
        same = (pd.to_numeric(group["Amount"], errors="coerce").round(2)
                .eq(pd.to_numeric(group["amount"], errors="coerce").round(2)))
    fit = gap[same & gap.ge(0) & gap.le(MATCH_MINUTES)]
    return fit.idxmin() if len(fit) else None


def review_reasons(rows: pd.DataFrame) -> pd.Series:
    """An invoice charged more than once: the charge IremboPay recorded counts - by its reference (CyberSource: the
    Request ID = provider_reference), else by amount and time (MPGS, matched_try), else the earliest; the others go
    to Exception Resolution (to refund)."""
    out = pd.Series("", index=rows.index, dtype=object)
    found = rows[rows["invoice_number"].notna()]
    ref = found["Gateway reference"].fillna("").astype(str)
    recorded = (found["provider_reference"].fillna("").astype(str) if "provider_reference" in found
                else pd.Series("", index=found.index))
    for _, group in found.groupby("invoice_number"):
        if len(group) < 2:
            continue
        group = group.sort_values("Charged at", kind="stable")
        hit = ref.loc[group.index].eq(recorded.loc[group.index]) & recorded.loc[group.index].ne("")
        keep = group.index[hit.to_numpy().argmax()] if hit.any() else (matched_try(group) or group.index[0])
        out[[i for i in group.index if i != keep]] = (
            f"Invoice credited again: charged again by the gateway; the charge counted is {ref.loc[keep]}")
    return out


def _route(reference) -> str:
    """The gateway of an IremboPay card payment, from its provider_reference: MPGS 'SESSION...', CyberSource 22 digits."""
    r = str(reference or "").strip()
    return "MPGS" if r.startswith("SESSION") else "CyberSource" if r.isdigit() and len(r) == 22 else ""


def stops_early(statements: list, payments: list, period) -> list:
    """02/12/2026 (from the notebook): an export that stops before the end of the period. For each account, the time of
    its last row; the IremboPay card payments of the period that no file has, paid on that account's gateway after
    that time, mean the account's file is cut short (e.g. bokc00052 ended at 15:46 on 29/11: 34 payments looked
    "paid in IremboPay, not charged"). -> [(False, line)] - a warning, the Run stays possible."""
    if not statements or not payments or period is None:
        return []
    stmt = pd.concat([f.data for f in statements], ignore_index=True)
    if stmt.empty:
        return []
    stmt = stmt.assign(**{"Charged at": pd.to_datetime(stmt["Charged at"], errors="coerce")})
    last = stmt.groupby("Account")["Charged at"].max()
    known_inv = set(stmt["Invoice"].dropna().astype(str).str.strip())
    known_ref = set(stmt["Gateway reference"].dropna().astype(str).str.strip())
    pay = pd.concat([f.data for f in payments], ignore_index=True)
    if pay.empty or "paid_at" not in pay:
        return []
    text = lambda col: pay[col].fillna("").astype(str).str.strip() if col in pay else pd.Series("", index=pay.index)
    paid = pd.to_datetime(pay["paid_at"], errors="coerce")
    end = pd.Timestamp(period.last_day).normalize() + pd.Timedelta(days=1)
    card = text("payment_provider").eq(PROVIDER) | text("payment_provider").eq("")
    if "transaction_status" in pay:
        card &= text("transaction_status").str.upper().isin(["SUCCESSFUL", ""])
    missing = (card & paid.ge(pd.Timestamp(period.start)) & paid.lt(end)
               & ~text("invoice_number").isin(known_inv) & ~text("provider_reference").isin(known_ref))
    route = text("provider_reference").map(_route)
    only = {(getattr(f, "balances", None) or {}).get("only_gateway") for f in statements} - {None}
    lines = []
    for account, t in last.items():
        gw = gateway_of(account)
        if pd.isna(t) or t >= end - pd.Timedelta(minutes=1) or (only and gw not in only):
            continue
        n = int((missing & route.eq(gw) & paid.gt(t)).sum())
        if n:
            lines.append((False, f"{gw} {account}: the file stops at {t:%d/%m %H:%M}, but IremboPay has {n:,} {gw} card "
                                 f"payment{'s' if n != 1 else ''} after that time that no file has → download this "
                                 f"account's export again, up to {end - pd.Timedelta(days=1):%d/%m}"))
    return lines


def check_files(statements: list, period=None, payments=None) -> tuple:
    """(days covered, lines, blocking): which gateway accounts were added and the days each covers. A missing
    account only warns (an account may have had no payment, or the report may be for one gateway only).
    period: the days missing are looked for inside the period only (01/12/2026: an export of 29/05 to 19/11 made
    July list every day of June to November). payments (02/12/2026): the IremboPay files, to find a file that stops
    early inside a day (stops_early)."""
    covered, lines, per_account = set(), [], {}
    for f in statements:
        days = set(pd.date_range(f.first, f.last))
        covered |= days
        for account in (getattr(f, "balances", None) or {}).get("accounts", []):
            per_account.setdefault(account, set()).update(days)
    if not covered:
        return covered, lines, []
    every_day = set(pd.date_range(min(covered), max(covered)) if period is None
                    else pd.date_range(period.start, period.last_day))
    # 30/11/2026: one gateway chosen in step 1 (e.g. MPGS alone): only its accounts are listed
    only = {(getattr(f, "balances", None) or {}).get("only_gateway") for f in statements} - {None}
    listed = [a for a, g in ACCOUNTS.items() if not only or g in only]
    for account in listed + sorted(set(per_account) - set(ACCOUNTS)):
        label = f"{gateway_of(account)} {account}"
        if account not in per_account:
            lines.append((False, f"{label}: no export added"))
            continue
        gaps = sorted(every_day - per_account[account])
        lines.append((not gaps, f"{label}: no export for {', '.join(sorted({f'{d:%d/%m}' for d in gaps}))}" if gaps
                      else f"{label}: {min(every_day):%d/%m} to {max(every_day):%d/%m} covered"))
    lines += stops_early(statements, payments or [], period)
    return covered, lines, []


# =====================================================================================================================
# 7. EXTRA SHEETS (and the table under the Summary)
# =====================================================================================================================
PER_GATEWAY = "Per gateway and account"
EXTRA_SHEETS = ["Failed tries", "Why cards are declined", "Charged then reversed", PER_GATEWAY]


def per_gateway(rep: pd.DataFrame, whole: dict) -> pd.DataFrame:
    """Charged, matched, pending and charged more than once, per gateway and account and currency, with a total
    per gateway and for all gateways."""
    processed = whole["processed"]
    extra = rep["is_extra_credit"].astype(bool) if "is_extra_credit" in rep else pd.Series(False, index=rep.index)
    inside = rep["period"].eq("current") if "period" in rep else pd.Series(True, index=rep.index)
    rows = []
    for gw in GATEWAYS + sorted(set(rep["Gateway"].dropna()) - set(GATEWAYS)):
        mine = rep["Gateway"].eq(gw)
        if not (mine & (processed | extra)).any():
            continue
        for (account, cur), g in rep[mine].groupby(["Account", "Currency"], dropna=False):
            i = g.index
            rows.append({"Gateway": gw, "Account": account, "Currency": cur,
                         "Charged (processed)": int(processed[i].sum()), "Matched in IremboPay": int(whole["received"][i].sum()),
                         "Pending": int(whole["pending"][i].sum()),
                         "Charged more than once": int(rep.loc[i][extra[i] & inside[i]]["invoice_number"].nunique()),
                         "Total amount": float(g.loc[processed[i], "Amount"].sum())})
        i = rep.index[mine]
        rows.append({"Gateway": gw, "Account": "All", "Currency": None, "Charged (processed)": int(processed[i].sum()),
                     "Matched in IremboPay": int(whole["received"][i].sum()), "Pending": int(whole["pending"][i].sum()),
                     "Charged more than once": int(rep.loc[i][extra[i] & inside[i]]["invoice_number"].nunique()),
                     "Total amount": None})
    rows.append({"Gateway": "All gateways", "Account": None, "Currency": None,
                 "Charged (processed)": int(processed.sum()), "Matched in IremboPay": int(whole["received"].sum()),
                 "Pending": int(whole["pending"].sum()),
                 "Charged more than once": int(rep[extra & inside]["invoice_number"].nunique()), "Total amount": None})
    return pd.DataFrame(rows)


def extra_sheets(rep, attempts, start, end, whole) -> dict:
    """The card sheets of the report:
        Failed tries             every failed card try of the period, with the error in plain words and whether the
                                 invoice was paid on a later try
        Why cards are declined   the errors of those tries, most frequent first
        Charged then reversed    charges the gateway cancelled afterwards (e.g. its fraud rules)
        Per gateway and account  the summary per gateway and account (also under the Summary)"""
    from services import cards
    att = attempts[(attempts["Charged at"] >= start) & (attempts["Charged at"] < end)]
    paid = set(rep.loc[whole["processed"], "invoice_number"].dropna())
    # 02/12/2026 (from the notebook): a card payment after the period's end, in the files, is a later payment too
    # (failed at 21:08 on the last day, paid at 00:11 the next day: not a failure)
    after = set(attempts.loc[attempts["Status"].eq("Charged") & (attempts["Charged at"] >= end), "invoice_number"]
                .dropna())
    tries = att[att["Status"].eq("Failed")].assign(
        **{"Paid later": lambda x: [("Yes" if i in paid else "Yes (after the period)" if i in after else "No")
                                    for i in x["invoice_number"]]})
    tries = tries.rename(columns={"invoice_number": "Invoice number"})[
        ["Charged at", "Gateway", "Account", "Invoice number", "Amount", "Currency", "Card", "Error", "Reason code",
         "Paid later", "Gateway reference"]].rename(columns={"Charged at": "Tried at"})
    declined = cards.decline_reasons({"frames": {"Failed tries": tries.rename(columns={"Invoice number": "Invoice"})}})
    rev = att[att["Status"].eq("Reversed")]
    reversed_ = att[att["Status"].eq("Charged") & att["invoice_number"].isin(set(rev["invoice_number"]))]
    reversed_ = reversed_.merge(rev[["invoice_number", "Error", "Reason code"]].drop_duplicates("invoice_number")
                                .rename(columns={"Error": "Why reversed", "Reason code": "Reversal code"}),
                                on="invoice_number", how="left")[
        ["Charged at", "Gateway", "Account", "invoice_number", "Amount", "Currency", "Card", "Why reversed",
         "Reversal code", "Gateway reference"]].rename(columns={"invoice_number": "Invoice number"})
    return {"Failed tries": tries.reset_index(drop=True), "Why cards are declined": declined,
            "Charged then reversed": reversed_.reset_index(drop=True), PER_GATEWAY: per_gateway(rep, whole)}


def summary_extra(sheets: dict) -> dict:
    """(engine hook) Tables written under the Summary's blocks: the per-gateway table."""
    return {PER_GATEWAY: sheets[PER_GATEWAY]} if PER_GATEWAY in sheets else {}

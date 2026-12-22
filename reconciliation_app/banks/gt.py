"""
GT BANK (Guaranty Trust Bank Rwanda)
====================================
Everything that is specific to GT Bank (the common rules are in engine.py). Added on 16/12/2026 from the RWF
statements of 2025 and 2026 (34 payments); it works like I&M, with no manual review of the normal cases.

The GT Bank statement ("Account Statement" on the bank's website, Export Format EXCEL)
    - the ".xls" file is really a web page: it is read as text, not as a workbook
    - account details first (account, currency, period, opening balance), then one table, oldest first: Trans Date |
      Reference | Value Date | Debit | Credit | Balance | Remarks
    - one file per account: RWF, USD, EUR and GBP. Only RWF has had payments
      so far, so a missing USD, EUR or GBP file only warns
    - opening + credits - debits must give the last Balance, otherwise the file is refused. The Balance is not checked
      row by row: the bank does not always list the rows of one day in order
    - the bank says the transactions of the day can still be cancelled: the day the file was printed is not counted as
      covered, a later statement is needed for it

The payments
    - every credit is a payment, except the bank giving its own charges back ("GTBANK REFUND TO IREMBO ...")
    - the invoice is the 12-digit number starting with 8 in the Remarks, e.g. "TRANSFER IREMBO PAYMENT BILLID:
      886900001022 BANKREF: GTWORLD..."; a credit without one is Pending notification, not reviewed
    - a credit followed by a debit with the same Reference and amount was cancelled: not a payment (as for BPR)
    - 21/12/2026: the same when the bank takes a payment back with "FAILED TRANSFER" in the Remarks. The Reference of
      these rows is only "0", so the credit is found by its invoice and amount (the statement must hold both rows)
    - the Reference is not the provider_reference of IremboPay: an invoice credited twice counts its earliest credit

Dates: only days, no time. The Value Date sets the period and is compared with paid_at (a weekend payment has a weekend
Value Date and Monday's Trans Date).

CONTENTS
    1. Identity            4. Reading a statement
    2. Statement columns   5. SLA
    3. Files needed        6. Calculations (which row goes in which summary table)
"""
import html
import io
import re

import pandas as pd


# =====================================================================================================================
# 1. IDENTITY
# =====================================================================================================================
CODE = "GT"
NAME = "GT Bank"
FULL_NAME = "Guaranty Trust Bank Rwanda"
PROVIDER = "GT"                          # payment_provider in the IremboPay payment file
CURRENCIES = ["RWF", "USD", "EUR", "GBP"]
FILE_TYPES = ["xls", "html"]
DRIVE_STATEMENTS = "gt_statements_folder_id"     # read from Drive and filed by month, like BPR and BK
DRIVE_SORT = True
STATEMENT_SHEET = "GT Bank statement"
DETAILS_SHEET = "Matched details"
IREMBOPAY_SHEET = "Payment details"

COMPLETED_STATUSES = {"SETTLED", "PAID", "PAYOUT_INITIATED"}     # same as I&M
PENDING_STATUSES = {"NEW"}


# =====================================================================================================================
# 2. STATEMENT COLUMNS (as they are named on the GT Bank statement)
# =====================================================================================================================
COLUMNS = {
    "posted_date": "Trans Date",
    "payment_date": "Value Date",        # sets the period and is compared with paid_at (SLA)
    "description": "Remarks",
    "reference": "Reference",
    "amount": "Credit",                  # credits only
}
_TABLE = ["Trans Date", "Reference", "Value Date", "Debit", "Credit", "Balance", "Remarks"]


# =====================================================================================================================
# 3. FILES NEEDED (used by the checks of step 3)
# =====================================================================================================================
MONDAY_AFTER_WEEKEND = True              # Saturday and Sunday payments are posted on Monday (Trans Date)
DAY_BEFORE_CURRENCIES = []
ONE_FILE_PER_CURRENCY = False            # checked per currency in check_files: only RWF is required
MISSING_DAYS_BLOCK = False               # a day with no statement only warns
NO_INVOICE_PENDING = True
SEPARATE_CREDITED_AGAIN = True


# =====================================================================================================================
# 4. READING A STATEMENT
# =====================================================================================================================
_INVOICE = re.compile(r"(?<!\d)(8\d{11})(?!\d)")
_FAILED = r"(?i)FAILED\s+TRANSFER"
_BANK_REFUND = r"(?i)GT\s*BANK REFUND TO IREMBO"


def _text(cell: str) -> str:
    """The text of a piece of the web page, without its tags and repeated spaces."""
    return re.sub(r"\s+", " ", html.unescape(re.sub(r"(?s)<[^>]+>", " ", cell))).strip()


def _number(value: str) -> float:
    """'27,516.50' -> 27516.5; '' -> 0."""
    return float(value.replace(",", "") or 0)


def _dates(values: pd.Series) -> pd.Series:
    """'31-Mar-2026' or '31/Mar/2026' -> Timestamp; anything else -> NaT."""
    text = values.astype(str).str.strip().str.replace("/", "-", regex=False)
    return pd.to_datetime(text, format="%d-%b-%Y", errors="coerce").astype("datetime64[ns]")


def read_statement(content: bytes, name: str, excel_engine=None):
    """Return (rows, other_credits, info): the payments (text columns plus Currency), the number of other credits, and
    info (currency, the days covered, the balances). Raise ValueError with a plain message when the file is not a GT
    Bank statement or does not add up."""
    data = content if isinstance(content, (bytes, bytearray)) else io.BytesIO(content).read()
    page = bytes(data).decode("utf-8", errors="replace")
    if "GUARANTY TRUST BANK" not in page.upper():
        raise ValueError(f"{name}: this is not a GT Bank statement as exported from the bank's website (Account "
                         "Statement, Export Format EXCEL). A file saved again from Excel cannot be read.")

    def detail(label):
        found = re.search(rf'(?is)id="{label}"[^>]*>(.*?)</span>', page)
        return _text(found.group(1)) if found else ""

    currency = detail("lblCurrency").upper()
    if currency not in CURRENCIES:
        raise ValueError(f"{name}: the currency of the account is '{currency}', not {', '.join(CURRENCIES)}.")
    start, end, printed = _dates(pd.Series([re.sub(r"(?i)\s*to$", "", detail(label))
                                            for label in ("lblPeriod1", "lblPeriod2", "lblDate")]))
    if pd.isna(start) or pd.isna(end):
        raise ValueError(f"{name}: the period of the statement cannot be read.")

    # ---- the table: every row under its header
    rows = [[_text(cell) for cell in re.findall(r"(?is)<t[dh][^>]*>(.*?)</t[dh]>", row)]
            for row in re.findall(r"(?is)<tr[^>]*>((?:(?!<tr).)*?)</tr>", page)]
    if _TABLE not in rows:
        raise ValueError(f"{name}: the table is missing or its columns have changed (expected {', '.join(_TABLE)}).")
    rows = [row for row in rows[rows.index(_TABLE) + 1:] if len(row) == len(_TABLE)]
    body = pd.DataFrame(rows, columns=_TABLE, dtype=str)
    body["Reference"] = body["Reference"].str.lstrip("'").str.strip()
    try:
        debit, credit, balance = (body[c].map(_number).astype(float) for c in ("Debit", "Credit", "Balance"))
        opening = _number(detail("lblOpenBal"))
    except ValueError:
        raise ValueError(f"{name}: an amount cannot be read as a number.") from None
    if _dates(body["Trans Date"]).isna().any() or _dates(body["Value Date"]).isna().any():
        raise ValueError(f"{name}: a row has a date that cannot be read.")
    closing = balance.iloc[-1] if len(body) else opening
    total = opening + credit.sum() - debit.sum()
    if abs(total - closing) > 0.5:
        raise ValueError(f"{name}: the statement does not add up: opening {opening:,.2f} + credits - debits = "
                         f"{total:,.2f}, but the last Balance is {closing:,.2f}. Download it again.")

    # ---- the rows kept: the payments
    cancelled = pd.Series(False, index=body.index)
    for i in body.index[(debit > 0) & ~body["Reference"].isin(["", "0"])]:
        same = (~cancelled & body["Reference"].eq(body.at[i, "Reference"]) & credit.eq(debit[i])
                & (body.index < i))
        if same.any():
            cancelled[same[same].index[-1]] = True
    invoice = body["Remarks"].str.extract(_INVOICE)[0]
    for i in body.index[(debit > 0) & body["Reference"].isin(["", "0"]) & body["Remarks"].str.contains(_FAILED)
                        & invoice.notna()]:
        same = ~cancelled & invoice.eq(invoice[i]) & credit.eq(debit[i]) & (body.index < i)
        if same.any():
            cancelled[same[same].index[-1]] = True
    keep = (credit > 0) & ~cancelled & ~body["Remarks"].str.contains(_BANK_REFUND)
    out = body[keep].drop(columns=["Debit"]).copy()
    out["Currency"] = currency
    last = end if pd.isna(printed) else min(end, printed - pd.Timedelta(days=1))
    info = {"currency": currency, "date_from": min(start, last), "date_to": last, "first": start, "last": last,
            "balances": {"opening": opening, "closing": closing}}
    return out.reset_index(drop=True), int(((credit > 0) & ~keep).sum()), info


def clean_statement(statement: pd.DataFrame) -> pd.DataFrame:
    """Typed columns + the invoice number (matched with IremboPay)."""
    s = statement.copy()
    s["invoice_number"] = s["Remarks"].astype(str).str.extract(_INVOICE)[0]
    s["Credit"], s["Balance"] = s["Credit"].map(_number), s["Balance"].map(_number)
    s["Trans Date"], s["Value Date"] = _dates(s["Trans Date"]), _dates(s["Value Date"])
    return s


def channel(rows: pd.DataFrame) -> pd.Series:
    """Bank channel of a row, from its Remarks and Reference (shown in the review)."""
    out = pd.Series("Other", index=rows.index, dtype=object)
    out[rows["Reference"].astype(str).str.startswith("GTWORLD")] = "GTWorld app"
    out[rows["Remarks"].str.contains("VIA USSD", case=False)] = "USSD"
    return out


def check_files(statements: list) -> tuple:
    """(days covered, lines, blocking): the days of each currency. No RWF file blocks the run; no USD, EUR or GBP file
    only warns."""
    covered, lines, blocking = set(), [], []
    for currency in CURRENCIES:
        mine = [f for f in statements if f.currency == currency]
        if mine:
            days = set().union(*(pd.date_range(f.first, f.last) for f in mine))
            lines.append((True, f"GT Bank {currency}: {min(days):%d/%m} to {max(days):%d/%m}"))
            if currency == "RWF":
                covered = days
        elif currency == "RWF":
            lines.append((False, "GT Bank RWF: no file added → upload its statement"))
            blocking.append("GT Bank RWF: no file added.")
        else:
            lines.append((False, f"GT Bank {currency}: no file added (optional: the report is made without it)"))
    return covered, lines, blocking


# =====================================================================================================================
# 5. SLA: the paid_at day against the Value Date (0 days allowed by default; "Settings" in the side panel)
# =====================================================================================================================
def sla(rows: pd.DataFrame, sla_days: int):
    """(days difference, SLA status) per matched row: the paid_at day against the Value Date.
    Only GT Bank payments are checked; the others are "Not processed". A review decision (sla_override) wins."""
    diff = (rows["paid_at"].dt.normalize() - rows["Value Date"]).dt.days
    status = pd.Series("Cannot check", index=rows.index, dtype=object)
    has_date = diff.notna()
    within = diff.abs() <= sla_days
    status[has_date & within] = "On time"
    status[has_date & ~within] = "SLA violated"
    override = rows["sla_override"].ne("") & rows["payment_provider"].eq(PROVIDER)
    status[override] = rows.loc[override, "sla_override"]
    status[~rows["payment_provider"].eq(PROVIDER)] = "Not processed"
    return diff, status


# =====================================================================================================================
# 6. CALCULATIONS (one True/False per credit; the same as I&M)
# =====================================================================================================================
def received(rows: pd.DataFrame) -> pd.Series:
    """Notification received: in IremboPay, paid through GT Bank."""
    import engine                                 # (here: engine imports the banks)
    return engine.paid_through(rows, PROVIDER)


def pending(rows: pd.DataFrame) -> pd.Series:
    """Pending notification: in IremboPay but not paid (no paid_at), or a credit with no invoice number."""
    import engine                                 # (here: engine imports the banks)
    return engine.not_paid(rows, PENDING_STATUSES)


def duplicate(rows: pd.DataFrame) -> pd.Series:
    """Duplicate Payment: in IremboPay, paid (paid_at), but through another provider."""
    import engine                                 # (here: engine imports the banks)
    return engine.paid_elsewhere(rows, PROVIDER)


def review_reasons(rows: pd.DataFrame) -> pd.Series:
    """Why a credit still goes to Exception Resolution ("" = it does not): an invoice credited more than once, whose
    earliest credit (Value Date, then the statement's order) counts."""
    out = pd.Series("", index=rows.index, dtype=object)
    for _, group in rows[rows["invoice_number"].notna()].groupby("invoice_number"):
        group = group.sort_values("Value Date", kind="stable")
        for i in group.index[1:]:
            out[i] = f"Invoice credited again: the credit counted is the one of {group['Value Date'].iloc[0]:%d/%m/%Y}"
    return out

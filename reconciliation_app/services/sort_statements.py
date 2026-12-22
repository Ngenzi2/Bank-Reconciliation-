"""
NEW STATEMENTS FILED BY MONTH ON GOOGLE DRIVE (BPR, BK, 03/12/2026)
===================================================================
The BPR and BK statements are copied to Drive by a Power Automate flow, into the bank's folder itself. Before the
app reads that folder, each new file is moved into the folder of its month and given a plain name, from the days
INSIDE the file (not its name, not the day it arrived). 04/12/2026: named like the I&M statements and the reports'
month folders:

    BPR / 2026-11 / BPR_RWF_2026-11-17.xls
    BPR / 2026-08 / BPR_RWF_2026-08-14_to_2026-08-17.xlsx
    BK / 2026-11 / BK_RWF_2026-11-01_100081900003.csv            (BK: one file per account, two RWF accounts)
    BK / 2026-12 / BK_all_accounts_2026-12-11.xlsx               (16/12/2026: BK's workbook with a sheet per account)

A file over two months goes in the month that holds most of its days (BK's August statement starts on 28 July).

07/12/2026: a statement sent again (same bank, days, currency and account as one already filed):
    - the same content (Drive's md5 of the file): the new copy goes to "<month> / Replaced", the filed one stays
    - other content (rows added or changed): the new one takes the name, the old one goes to "<month> / Replaced"
    Two copies in the folder at the same time: the newest one wins. The app never reads "Replaced"; the team empties
    it by hand.

Agreed safety rules (03/12/2026):
    - the moves are made by a service account the team shares ONLY on the BPR and BK folders: it cannot see
      anything else on Drive (sorter_credentials_file in drive_settings.toml; not set = nothing is moved)
    - only the files directly in the bank's folder are looked at, and they only go into a month folder inside it
    - a file is moved and renamed, never deleted and never changed; its description says where it came from
    - a file that cannot be read as a statement of this bank stays where it is (listed in `left`)
    - "~$..." files (Excel makes one while a statement is open, and the flow copies it) are ignored, 16/12/2026
    - the month folders are made with the person's own sign-in, so the service account owns nothing

    sort(robot, folders, folder_id, bank, today=None) -> Sorted
"""
from __future__ import annotations

from dataclasses import dataclass, field
from pathlib import Path

import pandas as pd

import engine
from integrations.google_drive import FOLDER_MIME, DriveError, DriveFile
from services.drive_statements import REPLACED, is_excel_lock

MONTH = "%Y-%m"                         # "2026-11"


@dataclass
class Sorted:
    moved: list = field(default_factory=list)       # [(old name, "2026-11 / BPR_RWF_2026-11-17.xls")]
    replaced: list = field(default_factory=list)    # [(old name, filed name)] a new version took the filed one's place
    same: list = field(default_factory=list)        # [(old name, filed name)] the same file sent again: not used
    left: list = field(default_factory=list)        # [(name, why it stays)]


def month_of(first, last) -> str:
    """The month that holds most of the days from first to last (the first of them on a tie): "2026-11"."""
    days = pd.date_range(pd.Timestamp(first).normalize(), pd.Timestamp(last).normalize())
    counts = days.to_period("M").value_counts(sort=False).sort_index()
    return f"{counts.idxmax().to_timestamp():{MONTH}}"


def new_name(bank, read, old_name: str) -> str:
    """"BPR_RWF_2026-11-17.xls": the bank, its currency (BPR: "USD" in the name, as the app reads it; else the
    file's own currency), the days inside the file, the account when the file has one (BK) and the same extension.
    BK's workbook of several accounts: "BK_all_accounts_2026-12-11.xlsx" (some of the 5 only: their numbers)."""
    first, last = (pd.Timestamp(d) for d in (read.first, read.last))
    days = f"{first:%Y-%m-%d}" if first == last else f"{first:%Y-%m-%d}_to_{last:%Y-%m-%d}"
    balances = getattr(read, "balances", None) or {}
    accounts = balances.get("accounts") or {}
    if bank.CODE == "BK" and len(accounts) > 1:
        which = "all_accounts" if set(accounts) == set(bank.ACCOUNTS) else "_".join(sorted(accounts))
        return f"{bank.CODE}_{which}_{days}" + Path(old_name).suffix.lower()
    currency = read.currency or ("USD" if "USD" in old_name.upper() else "RWF")
    account = balances.get("account")
    return f"{bank.CODE}_{currency}_{days}" + (f"_{account}" if account else "") + Path(old_name).suffix.lower()


def _free(name: str, taken: set) -> str:
    """The name, or "name (2).ext", "name (3).ext", ... when a file of that name is already in the folder."""
    stem, ext, n = Path(name).stem, Path(name).suffix, 2
    out = name
    while out in taken:
        out, n = f"{stem} ({n}){ext}", n + 1
    return out


def sort(robot, folders, folder_id: str, bank, today=None) -> Sorted:
    """robot: the Drive client of the service account (it moves the files); folders: the person's Drive client
    (it finds or makes the month folders inside folder_id)."""
    bank = engine.get_bank(bank)
    today = pd.Timestamp(today or pd.Timestamp.now()).normalize()
    out = Sorted()
    types = {f".{t}" for t in bank.FILE_TYPES}
    loose = sorted((f for f in robot.list_children(folder_id) if f.mime != FOLDER_MIME and not is_excel_lock(f.name)),
                   key=lambda f: f.modified)
    taken = {}                                      # month folder -> {name: file} already in it
    for f in loose:                                 # oldest first: a newer copy replaces an older one
        if Path(f.name).suffix.lower() not in types:
            out.left.append((f.name, "not a statement file (" + (Path(f.name).suffix or "no extension") + ")"))
            continue
        try:
            read = engine.read_bank_file(f.name, robot.download(f.id, f.mime), bank)
        except (engine.ReconError, DriveError) as err:
            out.left.append((f.name, str(err)))
            continue
        month = month_of(read.first, read.last)
        month_id = folders.find_or_create_folder(folder_id, month)
        if month_id not in taken:
            taken[month_id] = {c.name: c for c in robot.list_children(month_id) if c.mime != FOLDER_MIME}
        name = new_name(bank, read, f.name)
        note = f"Filed here by the reconciliation app on {today:%d/%m/%Y}. Original name: {f.name}"
        filed = taken[month_id].get(name)
        try:
            if filed is not None:
                old_id = folders.find_or_create_folder(month_id, REPLACED)
                kept = {c.name for c in robot.list_children(old_id)}
                if filed.md5 and filed.md5 == f.md5:          # the same file again: the filed one stays
                    robot.move(f.id, folder_id, old_id, _free(name, kept),
                               f"{note}. The same file as {name}, already filed: not used.")
                    out.same.append((f.name, f"{month} / {name}"))
                    continue
                robot.move(filed.id, month_id, old_id, _free(name, kept),
                           f"Taken out on {today:%d/%m/%Y}: a newer version of this statement came ({f.name}).")
            moved = robot.move(f.id, folder_id, month_id, name, note)
        except DriveError as err:
            out.left.append((f.name, str(err)))
            continue
        taken[month_id][name] = DriveFile(moved.id or f.id, name, f.mime, md5=f.md5, parent=month_id)
        (out.replaced if filed is not None else out.moved).append((f.name, f"{month} / {name}"))
    return out

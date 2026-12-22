"""
Files the new BPR, BK and GT Bank statements on Google Drive by month (services/sort_statements.py), without opening the
app. Run every 30 minutes by the computer's task scheduler (03/12/2026); safe to run by hand at any time:

    python reconciliation_app/file_statements.py

Needs the same settings as the app (drive_settings.toml): the BPR / BK / GT Bank folders, the service account key
(sorter_credentials_file) and a Google sign-in. What it moved, and any problem, is written to
output/file_statements.log. A file it cannot read is left where it is and is not written again each time.
"""
from __future__ import annotations

from datetime import datetime
from pathlib import Path

import config
from integrations.google_drive import DriveClient
from services import sort_statements

LOG = Path(__file__).resolve().parent.parent / "output" / "file_statements.log"
BANKS = {"BPR": "bpr_statements_folder_id", "BK": "bk_statements_folder_id",
         "GT": "gt_statements_folder_id"}


def write(lines: list) -> None:
    if lines:
        LOG.parent.mkdir(parents=True, exist_ok=True)
        with open(LOG, "a", encoding="utf-8") as fh:
            fh.writelines(f"{datetime.now():%Y-%m-%d %H:%M}  {line}\n" for line in lines)


def already_said() -> set:
    try:
        return set(LOG.read_text(encoding="utf-8").splitlines()[-500:])
    except OSError:
        return set()


def main() -> None:
    settings = config.load()
    if not settings.sorter_credentials_file:
        write(["not filed: no sorter_credentials_file in drive_settings.toml"])
        return
    try:
        robot = DriveClient.connect_service_account(settings.sorter_credentials_file)
        mine = DriveClient.connect(settings)
    except Exception as err:
        write([f"not filed: {err}"])
        return
    said = {line[18:] for line in already_said()}
    lines = []
    for bank, key in BANKS.items():
        folder = getattr(settings, key, "")
        if not folder:
            continue
        try:
            done = sort_statements.sort(robot, mine, folder, bank)
        except Exception as err:
            lines.append(f"{bank}: not filed: {err}")
            continue
        lines += [f"{bank}: {old} -> {new}" for old, new in done.moved]
        lines += [f"{bank}: {old} -> {new} (newer version; the old one is in Replaced)" for old, new in done.replaced]
        lines += [f"{bank}: {old} sent again, the same as {new}: put in Replaced" for old, new in done.same]
        lines += [line for line in (f"{bank}: left in the folder: {n} ({why})" for n, why in done.left)
                  if line not in said]
    write(lines)


if __name__ == "__main__":
    main()

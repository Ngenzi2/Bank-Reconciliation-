"""
THE DASHBOARD'S FIGURES, REMEMBERED ON THIS COMPUTER BETWEEN SESSIONS
=====================================================================
Reading a report from Google Drive takes seconds (download + open); its figures never change while the file is the
same. So the figures of each report are kept in output/.dashboard_facts.pkl (output/ stays on this computer, like
the review decisions), keyed by the report's Drive file ID and its last-modified date: a new or replaced report is
read again from Drive, the others are not. The figures are always those of the report on Drive. A report that cannot
be shown (e.g. not made by this app) is kept with its message (17/11/2026): it is not downloaded again until it
changes on Drive.

    load(path)              {key: [facts] or message} (empty when there is no file, it cannot be read, or VERSION
                            changed)
    save(path, entries)     add / replace entries and drop those of reports no longer on Drive (keep = their keys)
    key(record)             "<file id>|<modified>"

Change VERSION when the way a report's figures are read changes (services/dashboard.py, engine.read_report): every
report is then read again once.
"""
from __future__ import annotations

import dataclasses
import pickle
import uuid
from pathlib import Path

VERSION = 5                     # 4: a notebook-made report's own merchant table is read too; 5: Follow-up applied


def key(record) -> str:
    return f"{record.file_id}|{record.modified}"


def load(path: Path) -> dict:
    try:
        with open(path, "rb") as fh:
            saved = pickle.load(fh)
        return saved["facts"] if saved.get("version") == VERSION else {}
    except Exception:                                   # no file yet, or unreadable: the reports are read from Drive
        return {}


def save(path: Path, entries: dict, keep=None) -> None:
    """entries: {key: [facts]}; the facts are stored without their Drive record (it is attached again on load).
    keep: the keys of the reports now on Drive (the others are dropped). A failure to write is not an error: the
    dashboard still works, it just reads from Drive next time."""
    data = load(path)
    for k, facts in entries.items():          # 17/11/2026: a report that cannot be shown: its message (text)
        data[k] = facts if isinstance(facts, str) else [dataclasses.replace(f, record=None) for f in facts]
    if keep is not None:
        data = {k: v for k, v in data.items() if k in set(keep)}
    # 02/11/2026: a name of its own (uuid): two saves at the same time never write into the same file
    tmp = path.with_name(f".{path.name}.{uuid.uuid4().hex[:8]}.tmp")
    try:
        path.parent.mkdir(parents=True, exist_ok=True)
        with open(tmp, "wb") as fh:
            pickle.dump({"version": VERSION, "facts": data}, fh)
        tmp.replace(path)
    except Exception:                            # not saved: read from Drive again next time
        tmp.unlink(missing_ok=True)


def attach(facts, record):
    """The stored facts with the current Drive record of their report (a message, for a report that cannot be
    shown, as it is)."""
    return facts if isinstance(facts, str) else [dataclasses.replace(f, record=record) for f in facts]

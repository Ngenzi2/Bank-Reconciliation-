"""New BPR / BK statements filed by month on Drive (03/12/2026): only the files directly in the bank's folder, moved
into a month folder inside it, by the days inside each file; renamed, never deleted or changed; a file that cannot
be read stays where it is."""
import time

import pandas as pd

import config
import engine
from integrations.google_drive import FOLDER_MIME, DriveFile
from services import drive_statements as ds
from services import sort_statements as ss

BPR = "bpr-folder"


class FakeDrive:
    """One Drive: {id: DriveFile}; the content of a file is the days inside it ("2026-11-17" or "first|last")."""

    def __init__(self):
        self.items, self.content, self.moves, self.made = {}, {}, [], []

    def add(self, id_, name, parent, content="", folder=False, md5="", modified=""):
        self.items[id_] = DriveFile(id_, name, FOLDER_MIME if folder else "", modified=modified, md5=md5,
                                    parent=parent)
        self.content[id_] = content

    def list_children(self, folder_id, folders_only=False, name=None):
        return [f for f in self.items.values() if f.parent == folder_id]

    def download(self, file_id, mime="", http=None):
        return self.content[file_id].encode()

    def find_or_create_folder(self, parent_id, name):
        for f in self.items.values():
            if f.parent == parent_id and f.name == name and f.mime == FOLDER_MIME:
                return f.id
        self.made.append(name)
        self.add(f"folder-{name}", name, parent_id, folder=True)
        return f"folder-{name}"

    def move(self, file_id, from_id, to_id, name, note):
        f = self.items[file_id]
        assert f.parent == from_id
        self.moves.append((file_id, from_id, to_id, name, note))
        self.items[file_id] = DriveFile(file_id, name, f.mime, modified=f.modified, md5=f.md5, parent=to_id)
        return self.items[file_id]

    def trash(self, *args, **kwargs):
        raise AssertionError("sorting must never delete a file")

    def upload(self, *args, **kwargs):
        raise AssertionError("sorting must never write a file's content")


def fake_read(name, content, bank=None):
    text = content.decode()
    if text == "bad":
        raise engine.ReconError(f"{name}: the balances do not add up")
    first, last = (pd.Timestamp(d) for d in (text.split("|") * 2)[:2])
    currency = "USD" if getattr(bank, "CODE", bank) == "BK" and "usd" in name.lower() else ""
    account = {"balances": {"account": "100081900004"}} if getattr(bank, "CODE", bank) == "BK" else {}
    return engine.UploadedFile(name, "bank", engine.file_digest(content), pd.DataFrame(), currency, first, last, 1,
                               **account)


def folder_of(drive, file_id):
    return drive.items[drive.items[file_id].parent].name


def test_new_files_go_to_the_month_of_the_days_inside(monkeypatch):
    monkeypatch.setattr(engine, "read_bank_file", fake_read)
    drive = FakeDrive()
    drive.add("a", "novemmber 25 rwf.xlsx", BPR, "2026-11-25")
    drive.add("b", "november 30th.xlsx", BPR, "2026-11-30")             # arrived in December: still November
    drive.add("c", "nov 27 to 29th.xlsx", BPR, "2026-11-27|2026-11-29")
    drive.add("d", "oct 12 usd.xlsx", BPR, "2026-10-12")
    got = ss.sort(drive, drive, BPR, "BPR", today="2026-12-03")
    assert sorted(new for _, new in got.moved) == [
        "2026-10 / BPR_USD_2026-10-12.xlsx", "2026-11 / BPR_RWF_2026-11-25.xlsx",
        "2026-11 / BPR_RWF_2026-11-27_to_2026-11-29.xlsx", "2026-11 / BPR_RWF_2026-11-30.xlsx"]
    assert folder_of(drive, "b") == "2026-11" and got.left == []
    assert all(note.endswith(f"Original name: {drive_name}") for (_, _, _, _, note), drive_name in
               zip(drive.moves, ["novemmber 25 rwf.xlsx", "november 30th.xlsx", "nov 27 to 29th.xlsx",
                                 "oct 12 usd.xlsx"]))


def test_only_files_directly_in_the_bank_folder_are_moved(monkeypatch):
    monkeypatch.setattr(engine, "read_bank_file", fake_read)
    drive = FakeDrive()
    drive.add("m", "2026-11", BPR, folder=True)
    drive.add("old", "BPR_RWF_2026-11-17.xls", "m", "2026-11-17")       # already filed
    drive.add("other", "statement.xlsx", "elsewhere", "2026-11-18")      # another folder
    drive.add("new", "November 18.xls", BPR, "2026-11-18")
    got = ss.sort(drive, drive, BPR, "BPR")
    assert [m[0] for m in drive.moves] == ["new"]
    assert drive.items["old"].name == "BPR_RWF_2026-11-17.xls" and drive.items["other"].parent == "elsewhere"
    assert drive.moves[0][1:3] == (BPR, "m") and got.moved == [("November 18.xls", "2026-11 / BPR_RWF_2026-11-18.xls")]
    assert drive.made == []                                               # the month folder was there already


def test_a_file_that_cannot_be_read_stays_where_it_is(monkeypatch):
    monkeypatch.setattr(engine, "read_bank_file", fake_read)
    drive = FakeDrive()
    drive.add("bad", "november 4 rwf.xlsx", BPR, "bad")
    drive.add("txt", "delete.txt", BPR, "2026-12-03")
    got = ss.sort(drive, drive, BPR, "BPR")
    assert drive.moves == [] and drive.items["bad"].parent == BPR and drive.items["txt"].parent == BPR
    assert [n for n, _ in got.left] == ["november 4 rwf.xlsx", "delete.txt"]
    assert "balances do not add up" in got.left[0][1]


def test_a_newer_version_takes_the_place_of_the_filed_one(monkeypatch):
    monkeypatch.setattr(engine, "read_bank_file", fake_read)
    drive = FakeDrive()
    drive.add("m", "2026-11", BPR, folder=True)
    drive.add("old", "BPR_RWF_2026-11-17.xlsx", "m", "2026-11-17", md5="aaa")
    drive.add("new", "nov 17 more rows.xlsx", BPR, "2026-11-17", md5="bbb")
    got = ss.sort(drive, drive, BPR, "BPR")
    assert drive.items["new"].parent == "m" and drive.items["new"].name == "BPR_RWF_2026-11-17.xlsx"
    assert folder_of(drive, "old") == "Replaced" and drive.items[drive.items["old"].parent].parent == "m"
    assert got.replaced == [("nov 17 more rows.xlsx", "2026-11 / BPR_RWF_2026-11-17.xlsx")] and got.moved == []


def test_the_same_file_sent_again_is_not_used(monkeypatch):
    monkeypatch.setattr(engine, "read_bank_file", fake_read)
    drive = FakeDrive()
    drive.add("m", "2026-11", BPR, folder=True)
    drive.add("old", "BPR_RWF_2026-11-17.xlsx", "m", "2026-11-17", md5="aaa")
    drive.add("new", "nov 17.xlsx", BPR, "2026-11-17", md5="aaa")
    got = ss.sort(drive, drive, BPR, "BPR")
    assert drive.items["old"].parent == "m" and folder_of(drive, "new") == "Replaced"
    assert got.same == [("nov 17.xlsx", "2026-11 / BPR_RWF_2026-11-17.xlsx")] and got.moved == got.replaced == []
    assert len([f for f in drive.items.values() if f.parent == "m" and f.mime != FOLDER_MIME]) == 1


def test_two_copies_at_the_same_time_the_newest_wins(monkeypatch):
    monkeypatch.setattr(engine, "read_bank_file", fake_read)
    drive = FakeDrive()
    drive.add("late", "20261207-1040 dec 03.xlsx", BPR, "2026-12-03", md5="new", modified="2026-12-07T08:40:00Z")
    drive.add("early", "20261207-1016 dec 03.xlsx", BPR, "2026-12-03", md5="old", modified="2026-12-07T08:16:00Z")
    got = ss.sort(drive, drive, BPR, "BPR")
    assert folder_of(drive, "late") == "2026-12" and folder_of(drive, "early") == "Replaced"
    assert [n for n, _ in got.moved] == ["20261207-1016 dec 03.xlsx"] and [n for n, _ in got.replaced] == [
        "20261207-1040 dec 03.xlsx"]


def test_the_replaced_folder_is_never_read():
    files = [DriveFile("1", "BPR_RWF_2026-12-03.xlsx", folder="2026-12"),
             DriveFile("2", "BPR_RWF_2026-12-03.xlsx", folder="2026-12 / Replaced")]
    assert [f.id for f in ds.candidates(files, "")] == ["1"]


def test_bk_takes_the_currency_of_the_file(monkeypatch):
    monkeypatch.setattr(engine, "read_bank_file", fake_read)
    drive = FakeDrive()
    drive.add("u", "export usd.csv", "bk-folder", "2026-11-03")
    ss.sort(drive, drive, "bk-folder", "BK")
    assert drive.items["u"].name == "BK_USD_2026-11-03_100081900004.csv" and folder_of(drive, "u") == "2026-11"


def test_a_bk_workbook_of_every_account_is_named_so(monkeypatch):
    """16/12/2026: never named after one account, or that account's own file would take its place."""
    day = (pd.Timestamp("2026-12-11"),) * 2
    accounts = list(engine.get_bank("BK").ACCOUNTS)

    def named(some):
        read = engine.UploadedFile("x", "bank", "d", pd.DataFrame(), "RWF, USD", *day, 1,
                                   balances={"account": "", "accounts": {a: day for a in some}})
        return ss.new_name(engine.get_bank("BK"), read, "20261216-074516 IREMBO_STATEMENTS_20261211.xlsx")
    assert named(accounts) == "BK_all_accounts_2026-12-11.xlsx"
    assert named(accounts[:2]) == "BK_100011900002_100081900003_2026-12-11.xlsx"


def test_the_file_excel_makes_while_a_statement_is_open_is_ignored(monkeypatch):
    monkeypatch.setattr(engine, "read_bank_file", fake_read)
    names = ["20261216-074516 ~$IREMBO_STATEMENTS_20261214.xlsx", "~$nov 17.xlsx"]
    drive = FakeDrive()
    for name in names:
        drive.add(name, name, BPR, "bad")
    got = ss.sort(drive, drive, BPR, "BPR")
    assert drive.moves == [] and got.left == []
    assert ds.candidates([DriveFile(n, n) for n in names], "") == []


def test_a_file_over_two_months_goes_where_most_of_its_days_are():
    assert ss.month_of("2026-07-28", "2026-08-31") == "2026-08"       # BK's August statement
    assert ss.month_of("2026-09-22", "2026-10-13") == "2026-10"
    assert ss.month_of("2026-07-30", "2026-08-02") == "2026-07"         # 2 days each: the first month
    assert ss.month_of("2026-11-17", "2026-11-17") == "2026-11"


def test_ecobank_keeps_its_irembo_pay_files_only_bpr_takes_every_file():
    files = [DriveFile("1", "IREMBO PAY2026-11-03.xlsx"), DriveFile("2", "IREMBO_TACCT_TRANS.xlsx"),
             DriveFile("3", "BPR_RWF_2026-11-03.xlsx")]
    assert [f.id for f in ds.candidates(files, engine.option("ECO", "DRIVE_PREFIX", ""))] == ["1"]
    assert [f.id for f in ds.candidates(files, engine.option("BPR", "DRIVE_PREFIX", ""))] == ["1", "2", "3"]


def test_filing_runs_before_the_reading_and_a_problem_does_not_stop_it(tmp_path, monkeypatch):
    monkeypatch.setattr(engine, "read_bank_file", fake_read)
    ds._CONTENT.clear(); ds._LISTING.clear(); ds.JOBS.clear()

    class Listing(FakeDrive):
        def list_files(self, folder_id, extensions=(), depth=3):
            return [f for f in self.items.values() if f.mime != FOLDER_MIME]

        def thread_http(self, timeout=None):
            return None

    drive = Listing()
    drive.add("new", "November 18.xls", BPR, "2026-11-18")
    job = ds.start_job(("BPR", "w"), lambda: drive, BPR, "BPR", "2026-11-16", "2026-11-22", tmp_path / "c.pkl",
                       before=lambda client: ss.sort(client, client, BPR, "BPR"))
    while not job["done"]:
        time.sleep(0.01)
    assert job["before"].moved and [n for n, _ in job["result"].files] == ["BPR_RWF_2026-11-18.xls"]

    def broken(client):
        raise RuntimeError("the key file could not be used")
    job = ds.start_job(("BPR", "x"), lambda: drive, BPR, "BPR", "2026-11-16", "2026-11-22", tmp_path / "c.pkl",
                       before=broken)
    while not job["done"]:
        time.sleep(0.01)
    assert job["before_error"] == "the key file could not be used" and len(job["result"].files) == 1


def test_im_is_read_from_drive_but_never_filed():
    assert engine.option("IM", "DRIVE_STATEMENTS", "") == "im_statements_folder_id"
    assert not engine.option("IM", "DRIVE_SORT", False) and engine.option("BPR", "DRIVE_SORT", False)
    assert "im_statements_folder_id" in config.DriveSettings.__dataclass_fields__

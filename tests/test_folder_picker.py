"""services/folder_picker.py's contents(): the files of a chosen folder AND of every folder under it, any depth -
approved 2026-11-02, so choosing e.g. "Bpr-irembo" also reads its "July 2026", "August 2026", ... folders."""
from pathlib import Path

from services import folder_picker as fp


def _write(path: Path, data: bytes = b"x"):
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_bytes(data)


def test_files_of_nested_folders_are_found_too(tmp_path):
    _write(tmp_path / "top.xlsx")
    _write(tmp_path / "July 2026" / "1.xlsx")
    _write(tmp_path / "July 2026" / "2.csv")
    _write(tmp_path / "August 2026" / "Week 1" / "deep.xlsx")       # two levels down
    found = fp.contents(tmp_path, ["xlsx", "csv"])
    assert sorted(n for n, _ in found) == ["1.xlsx", "2.csv", "deep.xlsx", "top.xlsx"]


def test_only_the_asked_extensions_are_kept(tmp_path):
    _write(tmp_path / "statement.xlsx")
    _write(tmp_path / "notes.txt")
    found = fp.contents(tmp_path, ["xlsx"])
    assert [n for n, _ in found] == ["statement.xlsx"]


def test_a_hidden_folder_is_not_looked_into(tmp_path):
    _write(tmp_path / "seen.xlsx")
    _write(tmp_path / ".git" / "hidden.xlsx")
    found = fp.contents(tmp_path, ["xlsx"])
    assert [n for n, _ in found] == ["seen.xlsx"]


def test_an_excel_lock_file_is_skipped():
    import tempfile
    with tempfile.TemporaryDirectory() as d:
        d = Path(d)
        _write(d / "report.xlsx")
        _write(d / "~$report.xlsx")                     # Excel's own lock file for an open workbook
        found = fp.contents(d, ["xlsx"])
        assert [n for n, _ in found] == ["report.xlsx"]


def test_two_folders_can_each_have_a_file_of_the_same_name(tmp_path):
    _write(tmp_path / "A" / "1.xlsx", b"from A")
    _write(tmp_path / "B" / "1.xlsx", b"from B")
    found = fp.contents(tmp_path, ["xlsx"])
    assert sorted(content for _, content in found) == [b"from A", b"from B"]


def test_a_file_copied_in_later_is_found_and_the_others_are_not_read_again(tmp_path):
    _write(tmp_path / "old.csv")
    before = fp.listing(tmp_path, ["csv"])
    _write(tmp_path / "September" / "new.csv")
    now = fp.listing(tmp_path, ["csv"])
    changed = {p for p, stamp in now.items() if before.get(p) != stamp}
    assert [n for n, _ in fp.contents(tmp_path, ["csv"], only=changed)] == ["new.csv"]


def test_a_file_replaced_with_new_content_is_read_again(tmp_path):
    _write(tmp_path / "export.csv", b"a")
    before = fp.listing(tmp_path, ["csv"])
    _write(tmp_path / "export.csv", b"a longer export")
    now = fp.listing(tmp_path, ["csv"])
    assert [p.name for p, stamp in now.items() if before.get(p) != stamp] == ["export.csv"]


def test_no_folder_window_in_docker(monkeypatch):
    monkeypatch.setattr(fp.platform, "system", lambda: "Linux")
    monkeypatch.delenv("DISPLAY", raising=False)
    path, error = fp.browse_folder("Choose the folder")
    assert path is None and "/data" in error

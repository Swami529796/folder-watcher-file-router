"""Tests for file_router.py. Run with: python -m pytest"""
import csv
import hashlib
import shutil
import sys
import threading
import time
from datetime import datetime
from pathlib import Path

import pytest
import yaml

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

import file_router as fr  # noqa: E402

SAMPLE_INBOX = ROOT / "sample-data" / "inbox"
EXPECTED = ROOT / "sample-data" / "expected_routing.csv"

SMALL_RULES = {
    "settings": {"stable_seconds": 0.2, "max_wait_seconds": 5},
    "lookups": {"clients": {"Northgate Retail": "Northgate", "Kaveri Foods": "KaveriFoods"}},
    "rules": [
        {"name": "Bank CSV", "match": {"extension": "csv", "headers": ["Txn Date", "Narration"]},
         "extract": {"date": {"column": "Txn Date", "pick": "max", "date_format": "%d/%m/%Y"}},
         "rename": "Bank_{date:%Y-%m}.csv", "destination": "Bank/"},
        {"name": "Any CSV", "match": {"extension": ["csv"]}, "destination": "CSV/"},
        {"name": "Report by name", "match": {"name": "*report*"}, "destination": "Reports/"},
        {"name": "Invoice text", "match": {"extension": "txt", "text_contains": ["TAX INVOICE"]},
         "extract": {"invoice_no": r"Invoice No\s*:\s*(\S+)",
                     "date": {"regex": r"Invoice Date\s*:\s*(\S+)", "date_format": ["%d/%m/%Y", "%Y-%m-%d"]},
                     "client": {"regex": r"Bill To\s*:\s*(.+)", "lookup": "clients"}},
         "set": {"vendor": "ApexOffice"},
         "rename": "{vendor}_{invoice_no}_{date:%Y-%m-%d}.txt", "destination": "{client}/{date:%Y}/{date:%m}/Invoices/"},
        {"name": "Catch-all", "catch_all": True, "notify": "supervisor@example.com"},
    ],
}
INVOICE = "Apex Office Supplies\nTAX INVOICE\nInvoice No: BW/1058\nInvoice Date: 14/05/2026\nBill To: Northgate Retail Pvt Ltd\n"
BANK = "Hilltop Bank\nAccount Number,XXXX4521\n\nTxn Date,Narration,Debit,Credit\n03/05/2026,NEFT,100.00,\n28/05/2026,UPI,,50.00\n"


def make_cfg(tmp_path, rules=SMALL_RULES):
    path = tmp_path / "rules.yaml"
    path.write_text(yaml.safe_dump(rules, sort_keys=False), encoding="utf-8")
    (tmp_path / "Inbox").mkdir(exist_ok=True)
    return fr.load_config(path, workspace=tmp_path)


def put(cfg, name, text):
    path = cfg.inbox / name
    path.write_text(text, encoding="utf-8")
    return path


def plan(cfg, path, ctx=None):
    return fr.plan_file(fr.Candidate(path), cfg, ctx or fr.RunContext(known_hashes={}))


def snapshot(folder: Path) -> dict:
    """Every file under `folder` with its content hash and modified time."""
    return {p.relative_to(folder).as_posix(): (hashlib.sha256(p.read_bytes()).hexdigest(), p.stat().st_mtime_ns)
            for p in sorted(folder.rglob("*")) if p.is_file()}


def sample_cfg(tmp_path):
    shutil.copytree(SAMPLE_INBOX, tmp_path / "Inbox")
    cfg = fr.load_config(ROOT / "rules.yaml", workspace=tmp_path)
    cfg.stable_seconds = 0.2
    return cfg


def test_first_matching_rule_wins_and_the_catch_all_takes_the_rest(tmp_path):
    cfg = make_cfg(tmp_path)
    bank, other = put(cfg, "statement.csv", BANK), put(cfg, "export.csv", "a,b\n1,2\n")
    report, photo = put(cfg, "May report.txt", "hello"), put(cfg, "photo.jpg", "not really a photo")
    assert plan(cfg, bank).target.relative_to(cfg.library).as_posix() == "Bank/Bank_2026-05.csv"
    assert (plan(cfg, other).rule, plan(cfg, other).action) == ("Any CSV", "routed")
    assert plan(cfg, report).rule == "Report by name"
    d = plan(cfg, photo)
    assert (d.action, d.rule, d.note) == ("review", "Catch-all", "no rule matched")
    assert d.target.parent == cfg.library / "Needs review" and d.recipients == ["supervisor@example.com"]

    # swap the first two rules: the general CSV rule now claims the bank statement first
    swapped = {**SMALL_RULES, "rules": [SMALL_RULES["rules"][1], SMALL_RULES["rules"][0], *SMALL_RULES["rules"][2:]]}
    assert plan(make_cfg(tmp_path, swapped), bank).rule == "Any CSV"


def test_fields_are_extracted_and_fill_the_templates(tmp_path):
    cfg = make_cfg(tmp_path)
    d = plan(cfg, put(cfg, "scan0042.txt", INVOICE))
    assert d.action == "routed"
    assert d.fields == {"invoice_no": "BW/1058", "date": datetime(2026, 5, 14), "client": "Northgate",
                        "vendor": "ApexOffice"}
    # the slash in the invoice number cannot create a folder
    assert d.target.relative_to(cfg.library).as_posix() == "Northgate/2026/05/Invoices/ApexOffice_BW-1058_2026-05-14.txt"
    # the second date format is tried when the first does not fit
    d = plan(cfg, put(cfg, "iso.txt", INVOICE.replace("14/05/2026", "2026-06-02").replace("BW/1058", "A-1")))
    assert d.target.name == "ApexOffice_A-1_2026-06-02.txt"
    # a client that is not in the lookup: the rule matched, but the file goes to review with the reason
    d = plan(cfg, put(cfg, "other.txt", INVOICE.replace("Northgate Retail Pvt Ltd", "Orchid Hotels")))
    assert d.action == "review" and d.rule == "Invoice text" and "could not find: client" in d.note
    assert fr.render("{a}_{d:%d-%b}", {"a": 'x:y?"z', "d": datetime(2026, 5, 4)}) == "x-y--z_04-May"


def test_rules_file_problems_are_reported_clearly():
    bad = {"rules": [
        {"name": "Invoices", "match": {"extention": "pdf", "text_regex": "Invoice ("},
         "extract": {"no": "Invoice (\\d+)"}, "rename": "{vendor}_{no}.pdf", "destination": "C:/Invoices/"},
        {"name": "Everything else", "catch_all": True},
        {"name": "Never reached", "match": {"extension": "csv"}, "destination": "CSV/"},
    ]}
    problems = "\n".join(fr.validate_rules(bad))
    assert "unknown match condition 'extention' (did you mean 'extension'?)" in problems
    assert "text_regex 'Invoice (' is not a valid regular expression" in problems
    assert "rename uses {vendor} but no field 'vendor' is extracted or set" in problems
    assert "destination must be a folder inside the library" in problems
    assert "Rule 2 is a catch-all but is not the last rule: rule 3 could never match" in problems
    assert fr.validate_rules({"rules": [{"name": "x", "match": {"extension": "pdf"}, "destination": "a/"}]})[-1] \
        .startswith("No catch-all rule")
    assert fr.validate_rules(SMALL_RULES) == []


def test_same_content_goes_to_duplicates_within_a_run_across_runs_and_in_the_destination(tmp_path):
    cfg = make_cfg(tmp_path)
    put(cfg, "a.txt", INVOICE)
    put(cfg, "a_resend.txt", INVOICE)
    result = fr.run_once(cfg, out=lambda *_: None)
    assert [d.action for d in result.decisions] == ["routed", "duplicate"]
    assert (cfg.library / "Duplicates" / "a_resend.txt").read_text(encoding="utf-8") == INVOICE

    put(cfg, "sent again next week.txt", INVOICE)                  # history: logged in an earlier run
    d = fr.run_once(cfg, out=lambda *_: None).decisions[0]
    assert d.action == "duplicate" and "Northgate/2026/05/Invoices" in d.note

    # content already sitting in the destination folder (filed by hand, not in the log)
    (cfg.library / "Bank").mkdir()
    (cfg.library / "Bank" / "filed by hand.csv").write_text(BANK, encoding="utf-8")
    d = plan(cfg, put(cfg, "statement.csv", BANK))
    assert d.action == "duplicate" and "filed by hand.csv" in d.note


def test_an_existing_file_is_never_overwritten(tmp_path):
    cfg = make_cfg(tmp_path)
    target = cfg.library / "Northgate/2026/05/Invoices/ApexOffice_BW-1058_2026-05-14.txt"
    target.parent.mkdir(parents=True)
    target.write_text("the file that was already there", encoding="utf-8")
    put(cfg, "scan0042.txt", INVOICE)
    d = fr.run_once(cfg, out=lambda *_: None).decisions[0]
    assert d.action == "routed" and d.target.name == "ApexOffice_BW-1058_2026-05-14 (2).txt"
    assert "name clash" in d.note
    assert target.read_text(encoding="utf-8") == "the file that was already there"
    assert d.target.read_text(encoding="utf-8") == INVOICE
    # the low-level move refuses outright and leaves the source alone
    src = put(cfg, "again.txt", "x")
    with pytest.raises(FileExistsError):
        fr.move_verified(src, target, fr.sha256_file(src))
    assert src.exists() and target.read_text(encoding="utf-8") == "the file that was already there"


def test_a_growing_file_is_not_touched_until_it_stops_changing(tmp_path):
    path = tmp_path / "big_scan.pdf"
    path.write_bytes(b"%PDF")

    def writer(chunks=12):
        for _ in range(chunks):
            time.sleep(0.1)
            with open(path, "ab") as fh:
                fh.write(b"x" * 4096)

    thread = threading.Thread(target=writer)
    thread.start()
    ready, waiting = fr.wait_for_stable([path], stable_seconds=0.5, max_wait=10, poll=0.05)
    assert ready == [path] and waiting == []
    assert not thread.is_alive(), "declared ready while still being written"
    assert path.stat().st_size == 4 + 12 * 4096

    thread = threading.Thread(target=writer, kwargs={"chunks": 30})
    thread.start()
    ready, waiting = fr.wait_for_stable([path], stable_seconds=0.5, max_wait=1.0, poll=0.05)
    thread.join()
    assert ready == [] and waiting == [path]          # gave up waiting: left for the next run


def test_undo_puts_every_file_back_exactly_as_it_was(tmp_path):
    cfg = sample_cfg(tmp_path)
    before = snapshot(cfg.inbox)
    run = fr.run_once(cfg, out=lambda *_: None)
    assert snapshot(cfg.inbox) == {}
    restored, problems = fr.undo(cfg, out=lambda *_: None)
    assert (restored, problems) == (len(before), [])
    assert snapshot(cfg.inbox) == before                       # same names, bytes and modified times
    assert list(cfg.library.rglob("*")) == []                  # no files and no empty folders left behind
    assert fr.undo(cfg, run.run_id, out=lambda *_: None) == (0, [])    # already undone: nothing to do
    # the undone files are no longer "history", so routing again files them normally
    assert sum(d.action == "routed" for d in fr.run_once(cfg, out=lambda *_: None).decisions) == 21


def test_dry_run_changes_nothing(tmp_path):
    cfg = sample_cfg(tmp_path)
    before = snapshot(cfg.inbox)
    lines = []
    result = fr.run_once(cfg, dry_run=True, out=lines.append)
    assert lines[0].startswith("DRY RUN") and len(result.decisions) == len(before)
    assert snapshot(cfg.inbox) == before
    assert not cfg.library.exists() and not cfg.state.exists()     # no folders, no log, no drafts


def test_end_to_end_every_sample_file_ends_up_where_expected(tmp_path):
    cfg = sample_cfg(tmp_path)
    originals = {p.name: fr.sha256_file(p) for p in cfg.inbox.iterdir()}
    with open(EXPECTED, newline="", encoding="utf-8") as fh:
        expected = list(csv.DictReader(fh))
    assert sorted(r["file"] for r in expected) == sorted(originals)

    result = fr.run_once(cfg, out=lambda *_: None)
    actions = {d.name: d.action for d in result.decisions}
    for row in expected:
        filed = cfg.library / row["expected_path"]
        assert actions[row["file"]] == row["expected_action"], row["file"]
        assert filed.exists() and fr.sha256_file(filed) == originals[row["file"]], row["file"]
    assert list(cfg.inbox.iterdir()) == []
    assert sum(1 for p in cfg.library.rglob("*") if p.is_file()) == len(expected)   # nothing extra, nothing lost
    drafts = sorted(p.name for p in cfg.drafts.iterdir())
    assert drafts == [f"run001_{a}@example.com.eml" for a in
                      ("accounts-supervisor", "ap-team", "bank-recon", "payroll", "purchasing")]
    text, _ = fr.daily_summary(cfg, datetime.now().date())
    assert "Files handled: 29" in text

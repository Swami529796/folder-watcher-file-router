"""Folder Watcher and File Router.

Watches a shared "Inbox" folder where invoices, bank statements, purchase orders and
payroll files land with useless names ("scan0042.pdf", "Book1 (3).xlsx", "statement.csv"),
works out what each file is from rules in a YAML file, renames it to the house standard
and moves it to the right client / year / month folder. Nothing is ever lost:

    rules       evaluated in order, first match wins; a catch-all sends the rest to "Needs review"
    matching    extension, file-name glob or regex, size, text inside PDFs, CSV/Excel headers, a cell value
    fields      vendor, invoice number, date, account number... pulled out with regex and used in
                rename and destination templates such as "{vendor}_{invoice_no}_{date:%Y-%m-%d}.pdf"
    safety      waits until a file has stopped growing; never overwrites; moves by copy, verify
                SHA-256, then delete; same content seen before goes to "Duplicates"; files that
                cannot be read go to "Quarantine"; a dry run shows what WOULD happen
    audit       every decision is appended to a SQLite log (mirrored to CSV); `undo` reverses a
                run; `report` writes a daily summary; one .eml draft per recipient (never sent)

Watching uses polling with the standard library only (os.scandir on an interval).

Usage:
    python file_router.py                                   # demo: route a fresh copy of the sample inbox
    python file_router.py run --once --dry-run --inbox sample-data/inbox --library output/Library
    python file_router.py run --inbox "S:/Accounts/Inbox" --library "S:/Accounts/Clients"   # keep watching
    python file_router.py run --once --workspace output/demo                  # for a scheduled job
    python file_router.py undo --workspace output/demo                        # reverse the last run
    python file_router.py report --workspace output/demo --date 2026-06-03    # daily summary
    python file_router.py validate --config my_rules.yaml                     # check a rules file

Author : Swaminathan Narayanan
Repo   : https://github.com/Swami529796/folder-watcher-file-router
"""
from __future__ import annotations

import argparse
import csv
import difflib
import fnmatch
import hashlib
import io
import json
import logging
import os
import re
import shutil
import signal
import sqlite3
import string
import sys
import time
from collections import Counter, defaultdict
from dataclasses import dataclass, field
from datetime import date, datetime
from email.message import EmailMessage
from pathlib import Path

import yaml

HERE = Path(__file__).resolve().parent
DEFAULT_CONFIG = HERE / "rules.yaml"
SAMPLE_INBOX = HERE / "sample-data" / "inbox"
DEMO_WORKSPACE = HERE / "output" / "demo"
IMAGES = HERE / "images"

TEXT_PAGES = 3            # PDF pages read for matching (invoice headers are on page 1)
TABLE_ROWS = 200          # CSV / Excel rows read for matching and extraction
HEADER_SCAN_ROWS = 30     # a header row may sit below a preamble of up to this many rows
PARTIAL = ".partial"      # suffix of a copy in progress
CHUNK = 1024 * 1024

# Actions written to the audit log
ROUTED, REVIEW, DUPLICATE, QUARANTINE, ERROR, UNDONE = (
    "routed", "review", "duplicate", "quarantine", "error", "undone")
MOVED = (ROUTED, REVIEW, DUPLICATE, QUARANTINE)        # actions that moved a file (undo reverses these)
HISTORY = (ROUTED, REVIEW, QUARANTINE)                 # filed content that later copies are compared with

DEFAULT_SETTINGS = {
    "inbox": "output/Inbox",
    "library": "output/Library",
    "state": "output/state",
    "review_folder": "Needs review",
    "duplicates_folder": "Duplicates",
    "quarantine_folder": "Quarantine",
    "poll_seconds": 10,
    "stable_seconds": 5,
    "max_wait_seconds": 30,
    "ignore": ["~$*", "*.tmp", "*.partial", "*.crdownload", "Thumbs.db", "desktop.ini"],
    "notify_from": "file-router@example.com",
}
TOP_KEYS = {"settings", "lookups", "rules"}
RULE_KEYS = {"name", "match", "extract", "set", "rename", "destination", "notify", "catch_all"}
MATCH_KEYS = {"extension", "name", "name_regex", "min_size", "max_size",
              "text_contains", "text_regex", "headers", "cell_value"}
FIELD_KEYS = {"regex", "from", "column", "pick", "date_format", "lookup"}
BUILTIN_FIELDS = {"original", "stem", "ext", "received", "rule"}
SIZE_UNITS = {"b": 1, "kb": 1024, "mb": 1024 ** 2, "gb": 1024 ** 3}

logging.getLogger("pdfminer").setLevel(logging.ERROR)


# --------------------------------------------------------------------------- configuration

class RulesError(Exception):
    """The rules file has problems; `problems` lists each one in plain words."""

    def __init__(self, problems: list[str]):
        super().__init__("\n".join(problems))
        self.problems = problems


@dataclass
class Rule:
    name: str
    match: dict = field(default_factory=dict)
    extract: dict = field(default_factory=dict)
    set: dict = field(default_factory=dict)
    rename: str | None = None
    destination: str | None = None
    notify: list[str] = field(default_factory=list)
    catch_all: bool = False


@dataclass
class Config:
    rules: list[Rule]
    lookups: dict[str, dict[str, str]]
    inbox: Path
    library: Path
    state: Path
    review_folder: str = "Needs review"
    duplicates_folder: str = "Duplicates"
    quarantine_folder: str = "Quarantine"
    poll_seconds: float = 10
    stable_seconds: float = 5
    max_wait_seconds: float = 30
    ignore: list[str] = field(default_factory=list)
    notify_from: str = "file-router@example.com"

    @property
    def log_db(self) -> Path:
        return self.state / "audit_log.sqlite"

    @property
    def log_csv(self) -> Path:
        return self.state / "audit_log.csv"

    @property
    def drafts(self) -> Path:
        return self.state / "drafts"

    @property
    def reports(self) -> Path:
        return self.state / "reports"


def parse_size(value) -> int:
    """'5 MB' -> 5242880. Plain numbers are bytes."""
    if isinstance(value, bool):
        raise ValueError(f"not a size: {value!r}")
    if isinstance(value, (int, float)):
        return int(value)
    m = re.fullmatch(r"\s*(\d+(?:\.\d+)?)\s*([KMG]?B)\s*", str(value), flags=re.IGNORECASE)
    if not m:
        raise ValueError(f"not a size: {value!r} (use a number of bytes or e.g. '500 KB', '5 MB')")
    return int(float(m.group(1)) * SIZE_UNITS[m.group(2).lower()])


def as_list(value) -> list:
    return value if isinstance(value, list) else [value]


def _unknown(keys, allowed, where: str, what: str) -> list[str]:
    problems = []
    for key in keys:
        if key not in allowed:
            close = difflib.get_close_matches(str(key), sorted(allowed), n=1)
            hint = f" (did you mean '{close[0]}'?)" if close else f" (allowed: {', '.join(sorted(allowed))})"
            problems.append(f"{where}: unknown {what} '{key}'{hint}")
    return problems


def template_fields(template: str) -> list[tuple[str, str]]:
    """[(field name, format spec)] used in a template; raises ValueError on bad braces."""
    return [(name, spec or "") for _, name, spec, _ in string.Formatter().parse(template) if name is not None]


def validate_rules(data) -> list[str]:
    """Check a loaded rules file. Returns a list of problems (empty = fine)."""
    if not isinstance(data, dict):
        return ["The rules file must be a YAML mapping with 'settings', 'lookups' and 'rules' sections."]
    problems = _unknown(data, TOP_KEYS, "Rules file", "section")
    settings = data.get("settings") or {}
    if not isinstance(settings, dict):
        problems.append("'settings' must be a mapping of name: value")
        settings = {}
    problems += _unknown(settings, set(DEFAULT_SETTINGS), "settings", "setting")
    for key in ("poll_seconds", "stable_seconds", "max_wait_seconds"):
        if key in settings and (not isinstance(settings[key], (int, float)) or settings[key] < 0):
            problems.append(f"settings: '{key}' must be a number of seconds, 0 or more (got {settings[key]!r})")

    lookups = data.get("lookups") or {}
    if not isinstance(lookups, dict) or not all(isinstance(t, dict) for t in lookups.values()):
        problems.append("'lookups' must be a mapping of table name -> {text found: value to use}")
        lookups = {}

    rules = data.get("rules")
    if not isinstance(rules, list) or not rules:
        return problems + ["'rules' must be a non-empty list of rules"]

    seen_names: set[str] = set()
    catch_all_at = None
    for i, rule in enumerate(rules, 1):
        if not isinstance(rule, dict):
            problems.append(f"Rule {i}: must be a mapping with at least 'name' and 'match'")
            continue
        where = f"Rule {i} ({rule.get('name', 'no name')!r})"
        problems += _unknown(rule, RULE_KEYS, where, "key")
        name = rule.get("name")
        if not name or not isinstance(name, str):
            problems.append(f"Rule {i}: needs a 'name'")
        elif name in seen_names:
            problems.append(f"{where}: the name is used by an earlier rule; names must be unique")
        else:
            seen_names.add(name)

        if rule.get("catch_all"):
            if catch_all_at is None:
                catch_all_at = i
            if rule.get("match"):
                problems.append(f"{where}: a catch-all takes every file; remove its 'match' section")
        else:
            match = rule.get("match")
            if not isinstance(match, dict) or not match:
                problems.append(f"{where}: needs a 'match' section with at least one condition")
                match = {}
            problems += _unknown(match, MATCH_KEYS, where, "match condition")
            for key in ("name_regex", "text_regex"):
                for pattern in as_list(match.get(key, [])):
                    try:
                        re.compile(pattern)
                    except (re.error, TypeError) as exc:
                        problems.append(f"{where}: {key} '{pattern}' is not a valid regular expression ({exc})")
            for key in ("min_size", "max_size"):
                if key in match:
                    try:
                        parse_size(match[key])
                    except ValueError as exc:
                        problems.append(f"{where}: {key}: {exc}")
            for key in ("headers", "text_contains", "extension", "name"):
                if key in match and not all(isinstance(v, str) and v for v in as_list(match[key])):
                    problems.append(f"{where}: {key} must be text or a list of text")
            if not rule.get("destination"):
                problems.append(f"{where}: needs a 'destination' folder template, e.g. '{{client}}/{{date:%Y}}/Invoices/'")

        # fields: extracted, set as constants, or built in
        extract = rule.get("extract") or {}
        set_values = rule.get("set") or {}
        if not isinstance(extract, dict):
            problems.append(f"{where}: 'extract' must be a mapping of field name -> regex or settings")
            extract = {}
        if not isinstance(set_values, dict):
            problems.append(f"{where}: 'set' must be a mapping of field name -> fixed value")
            set_values = {}
        date_fields = {"received"}
        for fname, spec in extract.items():
            fwhere = f"{where}, field '{fname}'"
            if isinstance(spec, str):
                spec = {"regex": spec}
            if not isinstance(spec, dict):
                problems.append(f"{fwhere}: give a regex, or a mapping with regex / column / date_format / lookup")
                continue
            problems += _unknown(spec, FIELD_KEYS, fwhere, "setting")
            if "regex" not in spec and "column" not in spec:
                problems.append(f"{fwhere}: needs a 'regex' (with one capture group) or a 'column'")
            for pattern in as_list(spec.get("regex", [])):
                try:
                    if re.compile(pattern).groups < 1:
                        problems.append(f"{fwhere}: regex '{pattern}' needs a capture group ( ) around the value")
                except (re.error, TypeError) as exc:
                    problems.append(f"{fwhere}: regex '{pattern}' is not valid ({exc})")
            if spec.get("from", "content") not in ("content", "name"):
                problems.append(f"{fwhere}: 'from' must be 'content' or 'name'")
            if spec.get("pick", "first") not in ("first", "last", "min", "max"):
                problems.append(f"{fwhere}: 'pick' must be first, last, min or max")
            if "lookup" in spec and spec["lookup"] not in lookups:
                problems.append(f"{fwhere}: lookup table '{spec['lookup']}' is not defined under 'lookups'")
            if "date_format" in spec:
                date_fields.add(fname)
        known = BUILTIN_FIELDS | set(extract) | set(set_values)
        for key in ("rename", "destination"):
            template = rule.get(key)
            if template is None:
                continue
            if not isinstance(template, str):
                problems.append(f"{where}: '{key}' must be text")
                continue
            try:
                used = template_fields(template)
            except ValueError as exc:
                problems.append(f"{where}: {key} template {template!r} has unbalanced braces ({exc})")
                continue
            for fname, spec in used:
                if fname not in known:
                    problems.append(f"{where}: {key} uses {{{fname}}} but no field '{fname}' is extracted or set "
                                    f"(available: {', '.join(sorted(known))})")
                elif "%" in spec and fname not in date_fields:
                    problems.append(f"{where}: {key} formats {{{fname}:{spec}}} as a date, "
                                    f"but '{fname}' has no date_format")
            if key == "destination" and (template.startswith(("/", "\\")) or re.match(r"^[A-Za-z]:", template)
                                         or ".." in re.split(r"[\\/]", template)):
                problems.append(f"{where}: destination must be a folder inside the library, not {template!r}")
        for address in as_list(rule.get("notify", [])):
            if not isinstance(address, str) or "@" not in address:
                problems.append(f"{where}: notify {address!r} is not an e-mail address")

    if catch_all_at is None:
        problems.append("No catch-all rule: add a last rule with 'catch_all: true' so unmatched files go to "
                        "'Needs review' instead of staying in the inbox")
    elif catch_all_at != len(rules):
        after = (f"rule {len(rules)}" if catch_all_at + 1 == len(rules)
                 else f"rules {catch_all_at + 1} to {len(rules)}")
        problems.append(f"Rule {catch_all_at} is a catch-all but is not the last rule: {after} could never match")
    return problems


def load_config(path: Path | str | None = None, *, inbox=None, library=None, state=None,
                workspace=None) -> Config:
    """Read and validate the rules file. Paths in the file are relative to the file itself."""
    path = Path(path) if path else DEFAULT_CONFIG
    if not path.exists():
        raise RulesError([f"Rules file not found: {path}"])
    try:
        data = yaml.safe_load(path.read_text(encoding="utf-8"))
    except yaml.YAMLError as exc:
        raise RulesError([f"The rules file is not valid YAML: {exc}"]) from None
    problems = validate_rules(data)
    if problems:
        raise RulesError(problems)

    settings = {**DEFAULT_SETTINGS, **(data.get("settings") or {})}
    base = path.resolve().parent

    def folder(cli_value, workspace_sub, key):
        if cli_value:
            return Path(cli_value).resolve()
        if workspace:
            return (Path(workspace) / workspace_sub).resolve()
        return (base / settings[key]).resolve()

    rules = []
    for raw in data["rules"]:
        rules.append(Rule(
            name=raw["name"], match=raw.get("match") or {},
            extract={k: ({"regex": v} if isinstance(v, str) else v) for k, v in (raw.get("extract") or {}).items()},
            set={k: str(v) for k, v in (raw.get("set") or {}).items()},
            rename=raw.get("rename"), destination=raw.get("destination"),
            notify=[a for a in as_list(raw.get("notify", [])) if a], catch_all=bool(raw.get("catch_all"))))
    lookups = {name: {str(k): str(v) for k, v in table.items()} for name, table in (data.get("lookups") or {}).items()}
    return Config(
        rules=rules, lookups=lookups,
        inbox=folder(inbox, "Inbox", "inbox"), library=folder(library, "Library", "library"),
        state=folder(state, "state", "state"),
        review_folder=settings["review_folder"], duplicates_folder=settings["duplicates_folder"],
        quarantine_folder=settings["quarantine_folder"], poll_seconds=float(settings["poll_seconds"]),
        stable_seconds=float(settings["stable_seconds"]), max_wait_seconds=float(settings["max_wait_seconds"]),
        ignore=list(settings["ignore"]), notify_from=settings["notify_from"])


# --------------------------------------------------------------------------- reading files

class UnreadableFile(Exception):
    """The file claims a type we can read (PDF, Excel) but cannot be parsed."""


def sha256_file(path: Path) -> str:
    digest = hashlib.sha256()
    with open(path, "rb") as fh:
        for chunk in iter(lambda: fh.read(CHUNK), b""):
            digest.update(chunk)
    return digest.hexdigest()


def cell_text(value) -> str:
    if value is None:
        return ""
    if isinstance(value, datetime):
        return value.strftime("%Y-%m-%d") if value.time() == datetime.min.time() else value.isoformat(" ")
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def read_pdf_text(path: Path) -> str:
    import pdfplumber
    with pdfplumber.open(path) as pdf:
        return "\n".join((page.extract_text() or "") for page in pdf.pages[:TEXT_PAGES])


def read_excel_rows(path: Path) -> list[list[str]]:
    from openpyxl import load_workbook
    workbook = load_workbook(path, read_only=True, data_only=True)
    try:
        rows = []
        for sheet in workbook.worksheets:
            for row in sheet.iter_rows(values_only=True, max_row=TABLE_ROWS):
                rows.append([cell_text(v) for v in row])
        return rows
    finally:
        workbook.close()


def decode_text(raw: bytes) -> str:
    for encoding in ("utf-8-sig", "cp1252"):
        try:
            return raw.decode(encoding)
        except UnicodeDecodeError:
            continue
    return raw.decode("latin-1")


class Candidate:
    """One file in the inbox. Content is read only when a rule needs it, and only once."""

    def __init__(self, path: Path):
        self.path = path
        self.name = path.name
        stat = path.stat()
        self.size = stat.st_size
        self.mtime = stat.st_mtime
        self.ext = path.suffix.lower().lstrip(".")
        self._sha: str | None = None
        self._loaded = False
        self._text: str | None = None
        self._rows: list[list[str]] | None = None
        self._error: str | None = None

    @property
    def sha256(self) -> str:
        if self._sha is None:
            self._sha = sha256_file(self.path)
        return self._sha

    def _load(self) -> None:
        if self._loaded:
            if self._error:
                raise UnreadableFile(self._error)
            return
        self._loaded = True
        try:
            if self.ext == "pdf":
                self._text = read_pdf_text(self.path)
            elif self.ext in ("xlsx", "xlsm"):
                self._rows = read_excel_rows(self.path)
                self._text = "\n".join("\t".join(row) for row in self._rows)
            elif self.ext in ("csv", "txt"):
                self._text = decode_text(self.path.read_bytes())
                if self.ext == "csv":
                    self._rows = [[c.strip() for c in row] for row in csv.reader(io.StringIO(self._text))][:TABLE_ROWS]
        except Exception as exc:  # any parser error means the file is damaged or not what it claims
            self._error = f"could not read this {self.ext.upper()} file ({type(exc).__name__}: {str(exc)[:120]})"
            raise UnreadableFile(self._error) from None

    def text(self) -> str | None:
        """Text content, or None for file types we do not read."""
        self._load()
        return self._text

    def rows(self) -> list[list[str]] | None:
        """Table rows for CSV / Excel, or None."""
        self._load()
        return self._rows


# --------------------------------------------------------------------------- matching and extraction

def header_row(rows: list[list[str]], headers: list[str]) -> int | None:
    """Index of the first row (within the first rows) that contains every header, else None."""
    wanted = {h.strip().casefold() for h in headers}
    for i, row in enumerate(rows[:HEADER_SCAN_ROWS]):
        if wanted <= {c.strip().casefold() for c in row}:
            return i
    return None


def rule_matches(rule: Rule, cand: Candidate) -> bool:
    """True when every condition of the rule holds. Cheap checks first, content last."""
    m = rule.match
    if "extension" in m and cand.ext not in {e.lower().lstrip(".") for e in as_list(m["extension"])}:
        return False
    if "name" in m and not any(fnmatch.fnmatch(cand.name.casefold(), p.casefold()) for p in as_list(m["name"])):
        return False
    if "name_regex" in m and not any(re.search(p, cand.name, re.IGNORECASE) for p in as_list(m["name_regex"])):
        return False
    if "min_size" in m and cand.size < parse_size(m["min_size"]):
        return False
    if "max_size" in m and cand.size > parse_size(m["max_size"]):
        return False
    if {"text_contains", "text_regex"} & set(m):
        text = cand.text()
        if text is None:
            return False
        folded = text.casefold()
        if not all(s.casefold() in folded for s in as_list(m.get("text_contains", []))):
            return False
        if not all(re.search(p, text, re.IGNORECASE | re.MULTILINE) for p in as_list(m.get("text_regex", []))):
            return False
    if {"headers", "cell_value"} & set(m):
        rows = cand.rows()
        if rows is None:
            return False
        if "headers" in m and header_row(rows, as_list(m["headers"])) is None:
            return False
        if "cell_value" in m:
            wanted = {v.strip().casefold() for v in as_list(m["cell_value"])}
            if not any(c.strip().casefold() in wanted for row in rows[:50] for c in row):
                return False
    return True


def parse_date(text: str, formats) -> datetime | None:
    for fmt in as_list(formats):
        try:
            return datetime.strptime(text.strip(), fmt)
        except ValueError:
            continue
    return None


def lookup_value(raw: str, table: dict[str, str]) -> str | None:
    """Exact key first, then the first key contained in the text (case-insensitive)."""
    folded = raw.strip().casefold()
    for key, value in table.items():
        if key.casefold() == folded:
            return value
    for key, value in table.items():
        if key.casefold() in folded:
            return value
    return None


def column_values(rows: list[list[str]], column: str) -> list[str]:
    i = header_row(rows, [column])
    if i is None:
        return []
    col = [c.strip().casefold() for c in rows[i]].index(column.strip().casefold())
    return [row[col] for row in rows[i + 1:] if col < len(row) and row[col].strip()]


def extract_one(spec: dict, cand: Candidate, lookups: dict) -> object | None:
    """Value of one field, or None when it cannot be found."""
    formats = spec.get("date_format")
    pick = spec.get("pick", "first")
    if "column" in spec:
        values = column_values(cand.rows() or [], spec["column"])
        if formats:
            values = [d for d in (parse_date(v, formats) for v in values) if d]
        if not values:
            return None
        value = {"first": values[0], "last": values[-1], "min": min(values), "max": max(values)}[pick]
        if formats:
            return value
        raw = str(value)
    else:
        source = cand.name if spec.get("from", "content") == "name" else (cand.text() or "")
        raw = None
        for pattern in as_list(spec["regex"]):
            found = re.search(pattern, source, re.IGNORECASE | re.MULTILINE)
            if found and found.group(1) and found.group(1).strip():
                raw = found.group(1).strip()
                break
        if raw is None:
            return None
    if "lookup" in spec:
        return lookup_value(raw, lookups[spec["lookup"]])
    if formats:
        return parse_date(raw, formats)
    return raw


def extract_fields(rule: Rule, cand: Candidate, lookups: dict) -> tuple[dict, list[str]]:
    """(fields, names of fields that could not be found)."""
    fields: dict = {"original": cand.name, "stem": cand.path.stem, "ext": cand.ext,
                    "received": datetime.fromtimestamp(cand.mtime), "rule": rule.name, **rule.set}
    missing = []
    for fname, spec in rule.extract.items():
        value = extract_one(spec, cand, lookups)
        if value is None:
            missing.append(fname)
        else:
            fields[fname] = value
    return fields, missing


def clean_part(value: str) -> str:
    """Make one value safe inside a file or folder name: 'BW/1058' -> 'BW-1058'."""
    value = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "-", str(value))
    value = re.sub(r"\s+", " ", value).strip(" .")
    return value or "_"


class _TemplateFormatter(string.Formatter):
    def format_field(self, value, format_spec):
        if isinstance(value, (datetime, date)):
            return value.strftime(format_spec or "%Y-%m-%d")
        return clean_part(format(value, format_spec))


def render(template: str, fields: dict) -> str:
    """Fill a template. Field values are cleaned so they cannot add folders or bad characters."""
    return _TemplateFormatter().format(template, **fields)


def render_folder(template: str, fields: dict) -> str:
    parts = [p.strip() for p in re.split(r"[\\/]", render(template, fields)) if p.strip()]
    if any(p in (".", "..") for p in parts):
        raise ValueError(f"destination {template!r} leaves the library")
    return "/".join(parts)


# --------------------------------------------------------------------------- planning one file

@dataclass
class Decision:
    source: Path
    name: str
    sha256: str
    size: int
    action: str
    rule: str
    target: Path | None = None
    fields: dict = field(default_factory=dict)
    note: str = ""
    recipients: list[str] = field(default_factory=list)


@dataclass
class RunContext:
    known_hashes: dict[str, str]                      # sha256 -> where that content was filed
    taken: set[str] = field(default_factory=set)      # targets claimed in this run (case-folded)
    folder_hashes: dict[Path, dict[str, str]] = field(default_factory=dict)


def path_key(path: Path) -> str:
    return str(path).casefold()


def unique_target(folder: Path, name: str, ctx: RunContext) -> Path:
    """`folder/name`, or `name (2)`, `name (3)`... so an existing file is never overwritten."""
    stem, suffix = os.path.splitext(name)
    candidate, n = folder / name, 1
    while candidate.exists() or path_key(candidate) in ctx.taken:
        n += 1
        candidate = folder / f"{stem} ({n}){suffix}"
    return candidate


def same_content_in(folder: Path, sha: str, ctx: RunContext) -> str | None:
    """Name of a file already in `folder` with this SHA-256, if any."""
    if folder not in ctx.folder_hashes:
        hashes = {}
        if folder.is_dir():
            for entry in os.scandir(folder):
                if entry.is_file() and not entry.name.endswith(PARTIAL):
                    hashes[sha256_file(Path(entry.path))] = entry.name
        ctx.folder_hashes[folder] = hashes
    return ctx.folder_hashes[folder].get(sha)


def plan_file(cand: Candidate, cfg: Config, ctx: RunContext) -> Decision:
    """Decide what to do with one file. Reads the file; changes nothing on disk."""
    supervisor = cfg.rules[-1].notify
    base = dict(source=cand.path, name=cand.name, size=cand.size)

    def aside(action, folder, rule, note, fields=None):
        target = unique_target(cfg.library / folder, cand.name, ctx)
        return Decision(**base, sha256=sha, action=action, rule=rule, target=target,
                        fields=fields or {}, note=note, recipients=supervisor)

    sha = cand.sha256
    if cand.size == 0:
        return aside(QUARANTINE, cfg.quarantine_folder, "(empty-file check)",
                     "empty file (0 bytes): probably a failed upload or save; ask the sender again")
    if sha in ctx.known_hashes:
        return aside(DUPLICATE, cfg.duplicates_folder, "(duplicate check)",
                     f"same content (SHA-256) as {ctx.known_hashes[sha]}")

    for rule in cfg.rules:
        try:
            if rule.catch_all:
                note = "no rule matched"
                if cand.ext == "pdf" and not (cand.text() or "").strip():
                    note += " (the PDF has no text layer: probably a scanned image, needs OCR)"
                fields, _ = extract_fields(rule, cand, cfg.lookups)
                folder = render_folder(rule.destination, fields) if rule.destination else cfg.review_folder
                name = render(rule.rename, fields) if rule.rename else cand.name
                return Decision(**base, sha256=sha, action=REVIEW, rule=rule.name,
                                target=unique_target(cfg.library / folder, name, ctx), note=note,
                                recipients=rule.notify or supervisor)
            if not rule_matches(rule, cand):
                continue
            fields, missing = extract_fields(rule, cand, cfg.lookups)
        except UnreadableFile as exc:
            return aside(QUARANTINE, cfg.quarantine_folder, "(unreadable file)",
                         f"{exc} while checking rule '{rule.name}'")
        shown = {k: v for k, v in fields.items() if k not in BUILTIN_FIELDS}
        if missing:
            return aside(REVIEW, cfg.review_folder, rule.name,
                         f"looks like '{rule.name}' but could not find: {', '.join(missing)}", shown)
        try:
            folder = cfg.library / render_folder(rule.destination, fields)
            name = render(rule.rename, fields) if rule.rename else cand.name
        except (KeyError, ValueError) as exc:
            return aside(REVIEW, cfg.review_folder, rule.name, f"template could not be filled: {exc}", shown)
        existing = same_content_in(folder, sha, ctx)
        if existing:
            return aside(DUPLICATE, cfg.duplicates_folder, rule.name,
                         f"same content (SHA-256) already filed as {existing}", shown)
        target = unique_target(folder, name, ctx)
        note = ""
        if target.name != name:
            note = f"name clash: {name} already exists, saved as {target.name} (check for a near-duplicate)"
        return Decision(**base, sha256=sha, action=ROUTED, rule=rule.name, target=target, fields=shown,
                        note=note, recipients=rule.notify)
    raise AssertionError("validated rules always end with a catch-all")


def register(decision: Decision, cfg: Config, ctx: RunContext) -> None:
    """Remember a planned placement so later files in the same run see it."""
    if decision.target is None:
        return
    ctx.taken.add(path_key(decision.target))
    if decision.action in HISTORY:
        ctx.known_hashes.setdefault(decision.sha256, rel(decision.target, cfg))


# --------------------------------------------------------------------------- safe moves and waiting

def move_verified(src: Path, dst: Path, expected_sha: str) -> None:
    """Copy to a temporary name, check the SHA-256, rename into place, then delete the source.

    Never overwrites: if `dst` exists the move stops with FileExistsError. If anything fails,
    the source is left where it was.
    """
    if dst.exists():
        raise FileExistsError(f"{dst.name} already exists")
    dst.parent.mkdir(parents=True, exist_ok=True)
    tmp = dst.with_name(dst.name + PARTIAL)
    try:
        shutil.copy2(src, tmp)
        if sha256_file(tmp) != expected_sha:
            raise OSError("copy check failed: the copy's SHA-256 differs (the file changed or the disk is faulty)")
        if dst.exists():
            raise FileExistsError(f"{dst.name} appeared during the move")
        os.rename(tmp, dst)
    except BaseException:
        tmp.unlink(missing_ok=True)
        raise
    try:
        os.remove(src)
    except OSError:
        dst.unlink(missing_ok=True)       # keep exactly one copy: the original
        raise


def is_locked(path: Path) -> bool:
    """True when another program holds the file open for writing (Windows sharing lock)."""
    if not os.access(path, os.W_OK):
        return False                       # read-only file: cannot test, rely on size stability
    try:
        with open(path, "r+b"):
            return False
    except OSError:
        return True


def wait_for_stable(paths: list[Path], stable_seconds: float, max_wait: float,
                    stop=lambda: False, poll: float = 0.25) -> tuple[list[Path], list[Path]]:
    """Split files into (ready, still being written).

    A file is ready when its size and modified time have not changed for `stable_seconds`
    (judged from its modified time and from our own looks, at least two of them) and no
    other program has it open for writing. Waits at most `max_wait` seconds.
    """
    gap = min(1.0, stable_seconds)
    max_wait = max(max_wait, gap + 2 * poll)
    first_seen: dict[Path, tuple[tuple[int, int], float]] = {}
    pending, ready = list(paths), []
    start = time.monotonic()
    while pending:
        now_mono, now_wall, still = time.monotonic(), time.time(), []
        for path in pending:
            try:
                stat = path.stat()
            except FileNotFoundError:
                continue                   # removed by someone else before we touched it
            signature = (stat.st_size, stat.st_mtime_ns)
            seen = first_seen.get(path)
            if seen is None or seen[0] != signature:
                first_seen[path] = (signature, now_mono)
                still.append(path)
                continue
            watched = now_mono - seen[1]
            quiet = max(watched, now_wall - stat.st_mtime)
            if watched >= gap and quiet >= stable_seconds and not is_locked(path):
                ready.append(path)
            else:
                still.append(path)
        pending = still
        if not pending or stop() or time.monotonic() - start >= max_wait:
            break
        time.sleep(poll)
    order = {p: i for i, p in enumerate(paths)}
    return sorted(ready, key=order.get), pending


def scan_inbox(cfg: Config) -> tuple[list[Path], list[tuple[str, str]]]:
    """(files to consider in name order, [(ignored name, pattern)]). Sub-folders are not entered."""
    if not cfg.inbox.is_dir():
        raise FileNotFoundError(f"Inbox folder not found: {show(cfg.inbox)} (create it or pass --inbox)")
    files, ignored = [], []
    with os.scandir(cfg.inbox) as entries:
        for entry in entries:
            if not entry.is_file():
                continue
            pattern = next((p for p in cfg.ignore if fnmatch.fnmatch(entry.name.casefold(), p.casefold())), None)
            if pattern:
                ignored.append((entry.name, pattern))
            else:
                files.append(Path(entry.path))
    return sorted(files, key=lambda p: p.name.casefold()), sorted(ignored)


# --------------------------------------------------------------------------- audit log

SCHEMA = """
CREATE TABLE IF NOT EXISTS runs (
    run_id      INTEGER PRIMARY KEY AUTOINCREMENT,
    started_at  TEXT NOT NULL,
    finished_at TEXT,
    mode        TEXT NOT NULL,            -- once / watch / undo of run N
    inbox       TEXT NOT NULL,
    library     TEXT NOT NULL,
    files       INTEGER
);
CREATE TABLE IF NOT EXISTS decisions (
    id            INTEGER PRIMARY KEY AUTOINCREMENT,
    run_id        INTEGER NOT NULL REFERENCES runs(run_id),
    logged_at     TEXT NOT NULL,
    original_name TEXT NOT NULL,
    original_path TEXT NOT NULL,
    sha256        TEXT NOT NULL,
    size_bytes    INTEGER NOT NULL,
    rule          TEXT NOT NULL,
    fields        TEXT NOT NULL,          -- JSON of the extracted fields
    action        TEXT NOT NULL,          -- routed / review / duplicate / quarantine / error / undone
    new_path      TEXT NOT NULL,
    note          TEXT NOT NULL,
    undoes        INTEGER                 -- for 'undone' rows: the decision that was reversed
);
CREATE TRIGGER IF NOT EXISTS decisions_no_update BEFORE UPDATE ON decisions
BEGIN SELECT RAISE(ABORT, 'the audit log is append-only'); END;
CREATE TRIGGER IF NOT EXISTS decisions_no_delete BEFORE DELETE ON decisions
BEGIN SELECT RAISE(ABORT, 'the audit log is append-only'); END;
"""
LOG_COLUMNS = ["id", "run_id", "logged_at", "original_name", "original_path", "sha256", "size_bytes", "rule",
               "fields", "action", "new_path", "note", "undoes"]


def json_value(value) -> str:
    """Dates in the log as 2026-05-14 (with a time only when there is one)."""
    if isinstance(value, datetime) and value.time() == datetime.min.time():
        return value.date().isoformat()
    return value.isoformat() if isinstance(value, (datetime, date)) else str(value)


def now_text() -> str:
    return datetime.now().isoformat(sep=" ", timespec="seconds")


class AuditLog:
    """Append-only decision log in SQLite, mirrored row by row to a CSV file for Excel users."""

    def __init__(self, cfg: Config):
        cfg.state.mkdir(parents=True, exist_ok=True)
        self.csv_path = cfg.log_csv
        self.con = sqlite3.connect(cfg.log_db)
        self.con.row_factory = sqlite3.Row
        self.con.executescript(SCHEMA)

    def start_run(self, mode: str, cfg: Config) -> int:
        cur = self.con.execute("INSERT INTO runs (started_at, mode, inbox, library) VALUES (?, ?, ?, ?)",
                               (now_text(), mode, str(cfg.inbox), str(cfg.library)))
        self.con.commit()
        return cur.lastrowid

    def finish_run(self, run_id: int, files: int) -> None:
        self.con.execute("UPDATE runs SET finished_at = ?, files = ? WHERE run_id = ?", (now_text(), files, run_id))
        self.con.commit()

    def record(self, run_id: int, *, name, original_path, sha, size, rule, fields, action, new_path, note,
               undoes=None) -> None:
        values = [run_id, now_text(), name, str(original_path), sha, size, rule,
                  json.dumps(fields, default=json_value, sort_keys=True), action, str(new_path or ""), note, undoes]
        cur = self.con.execute(f"INSERT INTO decisions ({', '.join(LOG_COLUMNS[1:])}) VALUES "
                               f"({', '.join('?' * len(values))})", values)
        self.con.commit()
        new_file = not self.csv_path.exists()
        with open(self.csv_path, "a", newline="", encoding="utf-8") as fh:
            writer = csv.writer(fh)
            if new_file:
                writer.writerow(LOG_COLUMNS)
            writer.writerow([cur.lastrowid, *values])

    def close(self) -> None:
        self.con.close()


def read_log(cfg: Config) -> sqlite3.Connection | None:
    """Read-only connection, or None when nothing has been logged yet (a dry run never creates the log)."""
    if not cfg.log_db.exists():
        return None
    con = sqlite3.connect(f"{cfg.log_db.as_uri()}?mode=ro", uri=True)
    con.row_factory = sqlite3.Row
    return con


def history_hashes(cfg: Config) -> dict[str, str]:
    con = read_log(cfg)
    if con is None:
        return {}
    with con:
        rows = con.execute(f"""SELECT sha256, new_path FROM decisions
                               WHERE action IN ({','.join('?' * len(HISTORY))})
                                 AND id NOT IN (SELECT undoes FROM decisions WHERE undoes IS NOT NULL)
                               ORDER BY id""", HISTORY).fetchall()
    con.close()
    known: dict[str, str] = {}
    for row in rows:
        known.setdefault(row["sha256"], rel(Path(row["new_path"]), cfg))
    return known


# --------------------------------------------------------------------------- one pass over the inbox

def show(path: Path) -> str:
    """A path as short as possible for messages: relative to the current folder when inside it."""
    try:
        return Path(path).resolve().relative_to(Path.cwd().resolve()).as_posix()
    except ValueError:
        return str(path)


def rel(path: Path, cfg: Config) -> str:
    for root in (cfg.library, cfg.inbox):
        try:
            return Path(path).relative_to(root).as_posix()
        except ValueError:
            continue
    return Path(path).name


@dataclass
class RunResult:
    run_id: int | None
    decisions: list[Decision]
    waiting: list[Path]
    ignored: list[tuple[str, str]]
    drafts: list[Path]
    seconds: float


def run_once(cfg: Config, *, dry_run: bool = False, mode: str = "once", stop=lambda: False,
             out=print, quiet_when_empty: bool = False, report_ignored: bool = True) -> RunResult:
    """Route everything that is ready in the inbox right now."""
    started = time.perf_counter()
    files, ignored = scan_inbox(cfg)
    if not files and quiet_when_empty:
        return RunResult(None, [], [], ignored, [], 0.0)
    ready, waiting = wait_for_stable(files, cfg.stable_seconds, cfg.max_wait_seconds, stop) if files else ([], [])
    ctx = RunContext(known_hashes=history_hashes(cfg))
    log = None if dry_run or not ready else AuditLog(cfg)
    run_id = log.start_run(mode, cfg) if log else None
    label = "DRY RUN (nothing will be moved)" if dry_run else (f"Run {run_id}" if run_id else "Run")
    out(f"{label}: {len(ready)} file(s) ready in {show(cfg.inbox)}")

    decisions: list[Decision] = []
    try:
        for path in ready:
            if stop():
                out("  stop requested: the remaining files stay in the inbox for the next run")
                break
            try:
                cand = Candidate(path)
            except FileNotFoundError:
                out(f"  gone        {path.name} (removed by someone else before it was routed)")
                continue
            decision = plan_file(cand, cfg, ctx)
            if log:
                try:
                    move_verified(decision.source, decision.target, decision.sha256)
                except OSError as exc:
                    decision.note = f"move failed, file left in the inbox: {exc}"
                    decision.action, decision.target = ERROR, None
                log.record(run_id, name=decision.name, original_path=decision.source, sha=decision.sha256,
                           size=decision.size, rule=decision.rule, fields=decision.fields, action=decision.action,
                           new_path=decision.target, note=decision.note)
            register(decision, cfg, ctx)
            decisions.append(decision)
            where = rel(decision.target, cfg) if decision.target else "(stays in inbox)"
            out(f"  {decision.action:<11} {decision.name:<44} -> {where}")
            if decision.note:
                out(f"  {'':<11} ! {decision.note}")
        drafts = [] if dry_run else write_drafts(cfg, run_id, decisions)
    finally:
        if log:
            log.finish_run(run_id, len(decisions))
            log.close()

    for path in waiting:
        out(f"  waiting     {path.name} is still being written or is open in another program; left for the next run")
    for name, pattern in ignored if report_ignored else []:
        out(f"  ignored     {name} (matches the ignore pattern {pattern!r}; left in the inbox)")
    counts = Counter(d.action for d in decisions)
    seconds = time.perf_counter() - started
    out(f"{len(decisions)} file(s) in {seconds:.1f} sec: "
        + ", ".join(f"{counts[a]} {a}" for a in (ROUTED, REVIEW, DUPLICATE, QUARANTINE, ERROR) if counts[a]))
    if drafts:
        out(f"Notification drafts (not sent): {len(drafts)} in {show(cfg.drafts)}")
    return RunResult(run_id, decisions, waiting, ignored, drafts, seconds)


def watch(cfg: Config, out=print) -> None:
    """Poll the inbox every `poll_seconds` until Ctrl+C. The file being moved is always finished first."""
    stop = {"flag": False}

    def request_stop(signum, frame):
        if stop["flag"]:
            raise KeyboardInterrupt
        stop["flag"] = True
        out("Stopping after the current file... (press Ctrl+C again to force)")

    previous = signal.signal(signal.SIGINT, request_stop)
    out(f"Watching {show(cfg.inbox)} every {cfg.poll_seconds:g} sec. Press Ctrl+C to stop.")
    reported_ignored: set[str] = set()
    try:
        while not stop["flag"]:
            files, ignored = scan_inbox(cfg)
            for name, pattern in ignored:
                if name not in reported_ignored:
                    out(f"  ignored     {name} (matches {pattern!r})")
                    reported_ignored.add(name)
            if files:
                run_once(cfg, mode="watch", stop=lambda: stop["flag"], out=out, quiet_when_empty=True,
                         report_ignored=False)
            deadline = time.monotonic() + cfg.poll_seconds
            while not stop["flag"] and time.monotonic() < deadline:
                time.sleep(0.2)
    finally:
        signal.signal(signal.SIGINT, previous)
    out("Stopped cleanly.")


# --------------------------------------------------------------------------- notifications

def write_drafts(cfg: Config, run_id: int | None, decisions: list[Decision]) -> list[Path]:
    """One .eml draft per recipient listing what arrived for them. Drafts are never sent."""
    by_recipient: dict[str, list[Decision]] = defaultdict(list)
    for d in decisions:
        if d.action == ERROR:
            continue
        for address in d.recipients:
            by_recipient[address].append(d)
    if not by_recipient:
        return []
    cfg.drafts.mkdir(parents=True, exist_ok=True)
    written = []
    stamp = datetime.now().strftime("%d-%b-%Y %H:%M")
    for address, items in sorted(by_recipient.items()):
        msg = EmailMessage()
        msg["From"] = cfg.notify_from
        msg["To"] = address
        msg["Subject"] = f"[File Router] {len(items)} new file(s) filed (run {run_id}, {stamp})"
        msg["X-Unsent"] = "1"              # Outlook opens the file as an unsent draft
        lines = ["Hello,", "",
                 f"{len(items)} file(s) for you arrived in the shared inbox and were filed (run {run_id}, {stamp}).", ""]
        for d in items:
            lines.append(f"  {d.name}")
            lines.append(f"      {d.action}: {rel(d.target, cfg)}")
            if d.note:
                lines.append(f"      note: {d.note}")
        if any(d.action != ROUTED for d in items):
            lines += ["", "Files in Needs review, Duplicates or Quarantine need a person to look at them."]
        lines += ["", "This draft was written by the file router and has not been sent."]
        msg.set_content("\n".join(lines), cte="8bit")
        path = cfg.drafts / f"run{run_id:03d}_{clean_part(address)}.eml"
        path.write_bytes(bytes(msg))
        written.append(path)
    return written


# --------------------------------------------------------------------------- undo

def latest_run(con: sqlite3.Connection) -> int | None:
    row = con.execute(f"""SELECT MAX(run_id) FROM decisions
                          WHERE action IN ({','.join('?' * len(MOVED))})
                            AND id NOT IN (SELECT undoes FROM decisions WHERE undoes IS NOT NULL)""",
                      MOVED).fetchone()
    return row[0]


def prune_empty_folders(folder: Path, root: Path) -> None:
    """Remove `folder` and its parents while they are empty, stopping at `root`."""
    folder, root = folder.resolve(), root.resolve()
    while folder != root and root in folder.parents:
        try:
            folder.rmdir()                 # only succeeds when empty
        except OSError:
            return
        folder = folder.parent


def undo(cfg: Config, run_id: int | None = None, out=print) -> tuple[int, list[str]]:
    """Move every file of a run back to where it came from. Returns (files restored, problems)."""
    con = read_log(cfg)
    if con is None:
        out("Nothing to undo: the audit log is empty.")
        return 0, []
    with con:
        run_id = run_id or latest_run(con)
        rows = [] if run_id is None else con.execute(
            f"""SELECT * FROM decisions WHERE run_id = ? AND action IN ({','.join('?' * len(MOVED))})
                AND id NOT IN (SELECT undoes FROM decisions WHERE undoes IS NOT NULL) ORDER BY id DESC""",
            (run_id, *MOVED)).fetchall()
    con.close()
    if not rows:
        out(f"Nothing to undo{f' for run {run_id}' if run_id else ''}: no moved files that are not already undone.")
        return 0, []

    log = AuditLog(cfg)
    undo_run = log.start_run(f"undo of run {run_id}", cfg)
    out(f"Undoing run {run_id}: {len(rows)} file(s) (logged as run {undo_run})")
    restored, problems = 0, []
    try:
        for row in rows:
            filed, original = Path(row["new_path"]), Path(row["original_path"])
            problem = None
            if not filed.exists():
                problem = f"{rel(filed, cfg)} is no longer there; nothing to move back"
            elif sha256_file(filed) != row["sha256"]:
                problem = f"{rel(filed, cfg)} has been changed since it was filed; left in place"
            elif original.exists():
                problem = f"{original.name} already exists in the inbox again; left {rel(filed, cfg)} in place"
            if problem is None:
                try:
                    original.parent.mkdir(parents=True, exist_ok=True)
                    move_verified(filed, original, row["sha256"])
                except OSError as exc:
                    problem = f"could not move {rel(filed, cfg)} back: {exc}"
            if problem:
                problems.append(problem)
                out(f"  skipped   {problem}")
                continue
            log.record(undo_run, name=row["original_name"], original_path=filed, sha=row["sha256"],
                       size=row["size_bytes"], rule=row["rule"], fields={}, action=UNDONE, new_path=original,
                       note=f"reverses decision {row['id']} ({row['action']})", undoes=row["id"])
            prune_empty_folders(filed.parent, cfg.library)
            restored += 1
            out(f"  restored  {rel(filed, cfg):<62} -> {row['original_name']}")
    finally:
        log.finish_run(undo_run, restored)
        log.close()
    out(f"{restored} file(s) back in {show(cfg.inbox)}" + (f", {len(problems)} could not be undone" if problems else ""))
    return restored, problems


# --------------------------------------------------------------------------- daily report and charts

def daily_summary(cfg: Config, day: date) -> tuple[str, Path | None]:
    """Plain-text summary of everything the router did on `day`; also saved under state/reports."""
    con = read_log(cfg)
    rows = []
    if con is not None:
        with con:
            rows = con.execute("SELECT d.*, r.mode FROM decisions d JOIN runs r USING (run_id) "
                               "WHERE substr(d.logged_at, 1, 10) = ? ORDER BY d.id", (day.isoformat(),)).fetchall()
        con.close()
    title = f"File router: daily summary for {day:%d-%b-%Y}"
    lines = [title, "=" * len(title)]
    handled = [r for r in rows if r["action"] != UNDONE]
    if not rows:
        lines.append("No files were handled on this day.")
        return "\n".join(lines) + "\n", None
    runs = sorted({r["run_id"] for r in handled})
    lines.append(f"Runs: {len(runs)}   Files handled: {len(handled)}   Undone: "
                 f"{sum(r['action'] == UNDONE for r in rows)}")
    lines += ["", "By action"]
    counts = Counter(r["action"] for r in handled)
    for action in (ROUTED, REVIEW, DUPLICATE, QUARANTINE, ERROR):
        if counts[action]:
            lines.append(f"  {action:<12}{counts[action]:>4}")
    lines += ["", "By rule"]
    by_rule: dict[str, Counter] = defaultdict(Counter)
    for r in handled:
        by_rule[r["rule"]][r["action"]] += 1
    order = {rule.name: i for i, rule in enumerate(cfg.rules)}
    width = max(len(k) for k in by_rule) + 2
    for rule_name in sorted(by_rule, key=lambda k: (order.get(k, 99), k)):
        c = by_rule[rule_name]
        lines.append(f"  {rule_name:<{width}}" + ", ".join(f"{c[a]} {a}" for a in (ROUTED, REVIEW, DUPLICATE,
                                                                                     QUARANTINE, ERROR) if c[a]))
    attention = [r for r in handled if r["action"] != ROUTED]
    if attention:
        lines += ["", f"Needs a person ({len(attention)})"]
        for r in attention:
            lines.append(f"  {r['action']:<11} {r['original_name']:<32} {r['note']}")
    clashes = [r for r in handled if r["action"] == ROUTED and r["note"]]
    if clashes:
        lines += ["", "Filed under a new name because the name was taken (check for near-duplicates)"]
        for r in clashes:
            lines.append(f"  {r['original_name']:<32} -> {rel(Path(r['new_path']), cfg)}")
    text = "\n".join(lines) + "\n"
    cfg.reports.mkdir(parents=True, exist_ok=True)
    path = cfg.reports / f"daily_summary_{day.isoformat()}.txt"
    path.write_text(text, encoding="utf-8")
    return text, path


def tree_lines(paths: list[str]) -> list[str]:
    """['a/b/c.pdf', ...] -> lines of a folder tree drawn with box characters."""
    tree: dict = {}
    for p in paths:
        node = tree
        parts = p.split("/")
        for part in parts[:-1]:
            node = node.setdefault(part + "/", {})
        node[parts[-1]] = None
    lines: list[str] = []

    def walk(node: dict, prefix: str) -> None:
        keys = sorted(node, key=lambda k: (node[k] is None, k.casefold()))
        for i, key in enumerate(keys):
            last = i == len(keys) - 1
            lines.append(prefix + ("└── " if last else "├── ") + key)
            if node[key] is not None:
                walk(node[key], prefix + ("    " if last else "│   "))

    walk(tree, "")
    return lines


def make_charts(cfg: Config, run_id: int, out_dir: Path) -> list[Path]:
    """Before/after folder picture and a bar chart of files by rule and action, for one run."""
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt

    con = read_log(cfg)
    if con is None:
        return []
    with con:
        rows = con.execute("SELECT * FROM decisions WHERE run_id = ? AND action != ?", (run_id, UNDONE)).fetchall()
    con.close()
    if not rows:
        return []
    out_dir.mkdir(parents=True, exist_ok=True)
    navy, light, amber, grey = "#1F4E78", "#9DB7D5", "#E08A00", "#595959"
    colours = {ROUTED: navy, REVIEW: amber, DUPLICATE: light, QUARANTINE: grey, ERROR: "#B0B0B0"}
    counts = Counter(r["action"] for r in rows)
    set_aside = len(rows) - counts[ROUTED]

    # 1. before / after
    before = sorted((r["original_name"] for r in rows), key=str.casefold)
    after = ["Library/"] + tree_lines([rel(Path(r["new_path"]), cfg) for r in rows if r["new_path"]])
    height = max(len(before), len(after)) * 0.165 + 1.2
    fig, (left, right) = plt.subplots(1, 2, figsize=(13, height), gridspec_kw={"width_ratios": [0.8, 1.2]})
    for ax, heading, lines, colour in ((left, f"Inbox before: {len(before)} files", ["Inbox/"] +
                                        [("└── " if i == len(before) - 1 else "├── ") + n for i, n in enumerate(before)],
                                        grey),
                                       (right, f"After one run: {counts[ROUTED]} filed, {set_aside} set aside",
                                        after, navy)):
        ax.axis("off")
        ax.set_title(heading, loc="left", fontsize=11, color=colour, fontweight="bold")
        ax.text(0, 1, "\n".join(lines), va="top", ha="left", family="DejaVu Sans Mono", fontsize=7.6,
                color="#222222", transform=ax.transAxes, linespacing=1.25)
    fig.suptitle(f"{len(rows)} files with names like 'scan0042.pdf' renamed and filed by client, year, month "
                 f"and type", x=0.01, ha="left", fontsize=13, color=navy, fontweight="bold")
    fig.tight_layout(rect=(0, 0, 1, 0.985))
    before_after = out_dir / "before_after.png"
    fig.savefig(before_after, dpi=110)
    plt.close(fig)

    # 2. files by rule and action
    by_rule: dict[str, Counter] = defaultdict(Counter)
    for r in rows:
        by_rule[r["rule"]][r["action"]] += 1
    order = {rule.name: i for i, rule in enumerate(cfg.rules)}
    names = sorted(by_rule, key=lambda k: (order.get(k, len(order)), k))[::-1]
    fig, ax = plt.subplots(figsize=(10, 0.42 * len(names) + 1.6))
    lefts = [0] * len(names)
    for action in (ROUTED, REVIEW, DUPLICATE, QUARANTINE, ERROR):
        values = [by_rule[n][action] for n in names]
        if not any(values):
            continue
        ax.barh(names, values, left=lefts, color=colours[action], label=action, height=0.62)
        lefts = [a + b for a, b in zip(lefts, values)]
    for y, total in enumerate(lefts):
        ax.text(total + 0.08, y, str(total), va="center", fontsize=9, color=grey)
    ax.set_xlim(0, max(lefts) * 1.08 + 0.3)
    ax.spines[["top", "right"]].set_visible(False)
    ax.set_xlabel("Files", color=grey)
    ax.tick_params(colors=grey)
    ax.xaxis.get_major_locator().set_params(integer=True)
    ax.legend(frameon=False, loc="lower right", fontsize=9)
    ax.set_title(f"{counts[ROUTED]} of {len(rows)} files filed automatically; "
                 f"{set_aside} set aside for a person", loc="left", fontsize=12, color=navy, fontweight="bold")
    fig.tight_layout()
    by_rule_png = out_dir / "files_by_rule.png"
    fig.savefig(by_rule_png, dpi=110)
    plt.close(fig)
    return [before_after, by_rule_png]


# --------------------------------------------------------------------------- command line

def run_demo(config: Path | None, images: Path, out=print) -> RunResult:
    """Fresh copy of the sample inbox -> route it once -> daily summary -> README charts."""
    if DEMO_WORKSPACE.exists():
        shutil.rmtree(DEMO_WORKSPACE)
    shutil.copytree(SAMPLE_INBOX, DEMO_WORKSPACE / "Inbox")
    cfg = load_config(config, workspace=DEMO_WORKSPACE)
    out(f"Demo: copied {sum(1 for _ in (DEMO_WORKSPACE / 'Inbox').iterdir())} sample files to {show(cfg.inbox)}\n")
    result = run_once(cfg, out=out)
    text, path = daily_summary(cfg, date.today())
    out("\n" + text)
    if path:
        out(f"Daily summary saved to {show(path)}")
    if result.run_id:
        charts = make_charts(cfg, result.run_id, images)
        out("Charts: " + ", ".join(show(c) for c in charts))
    out(f"Audit log: {show(cfg.log_db)} and {show(cfg.log_csv)}")
    return result


def build_parser() -> argparse.ArgumentParser:
    common = argparse.ArgumentParser(add_help=False)
    common.add_argument("--config", help="rules file (default: rules.yaml next to this script)")
    common.add_argument("--workspace", help="one folder holding Inbox/, Library/ and state/ (overrides the settings)")
    common.add_argument("--inbox", help="folder to watch (overrides settings.inbox)")
    common.add_argument("--library", help="root folder that files are filed into (overrides settings.library)")
    common.add_argument("--state", help="folder for the audit log, drafts and reports (overrides settings.state)")

    parser = argparse.ArgumentParser(description="Route files from a shared inbox by rules, with an audit trail.",
                                     epilog="With no command, runs the demo on the bundled sample inbox.")
    sub = parser.add_subparsers(dest="command")
    run = sub.add_parser("run", parents=[common], help="route files (keeps watching unless --once)")
    run.add_argument("--once", action="store_true", help="one pass, then exit (for Task Scheduler / cron)")
    run.add_argument("--dry-run", action="store_true", help="show what WOULD happen; changes nothing (implies --once)")
    run.add_argument("--interval", type=float, help="seconds between polls (overrides settings.poll_seconds)")
    run.add_argument("--stable-seconds", type=float, help="a file must be unchanged this long before it is touched")
    undo_p = sub.add_parser("undo", parents=[common], help="move the files of a run back to the inbox")
    undo_p.add_argument("--run-id", type=int, help="run to undo (default: the last run)")
    report = sub.add_parser("report", parents=[common], help="daily summary (and optional charts)")
    report.add_argument("--date", help="YYYY-MM-DD (default: today)")
    report.add_argument("--charts", help="also draw the charts for the last run into this folder")
    sub.add_parser("validate", parents=[common], help="check the rules file and list every problem")
    demo = sub.add_parser("demo", parents=[common], help="route a fresh copy of the sample inbox")
    demo.add_argument("--images", default=str(IMAGES), help="folder for the README charts (default: images)")
    return parser


def main(argv: list[str] | None = None) -> int:
    argv = sys.argv[1:] if argv is None else argv
    parser = build_parser()
    args = parser.parse_args(argv or ["demo"])
    config = Path(args.config) if args.config else None
    try:
        if args.command == "demo":
            run_demo(config, Path(args.images))
            return 0
        cfg = load_config(config, inbox=args.inbox, library=args.library, state=args.state, workspace=args.workspace)
        if args.command == "validate":
            print(f"{args.config or 'rules.yaml'}: OK, {len(cfg.rules)} rules, the last one is the catch-all "
                  f"'{cfg.rules[-1].name}'")
        elif args.command == "run":
            if args.interval is not None:
                cfg.poll_seconds = args.interval
            if args.stable_seconds is not None:
                cfg.stable_seconds = args.stable_seconds
            if args.once or args.dry_run:
                result = run_once(cfg, dry_run=args.dry_run)
                return 1 if any(d.action == ERROR for d in result.decisions) else 0
            watch(cfg)
        elif args.command == "undo":
            _, problems = undo(cfg, args.run_id)
            return 1 if problems else 0
        elif args.command == "report":
            day = datetime.strptime(args.date, "%Y-%m-%d").date() if args.date else date.today()
            text, path = daily_summary(cfg, day)
            print(text)
            if path:
                print(f"Saved to {show(path)}")
            if args.charts:
                con = read_log(cfg)
                last = None
                if con is not None:
                    with con:
                        last = con.execute("SELECT MAX(run_id) FROM decisions WHERE action IN "
                                           f"({','.join('?' * len(MOVED))})", MOVED).fetchone()[0]
                    con.close()
                if last:
                    print("Charts: " + ", ".join(show(p) for p in make_charts(cfg, last, Path(args.charts))))
    except RulesError as exc:
        print(f"{args.config or 'rules.yaml'} has {len(exc.problems)} problem(s):")
        for problem in exc.problems:
            print(f"  - {problem}")
        return 2
    except FileNotFoundError as exc:
        print(f"Error: {exc}")
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())

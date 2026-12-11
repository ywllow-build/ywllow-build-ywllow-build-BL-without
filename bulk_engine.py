"""
bulk_engine.py
Core logic for bulk .xlsx generation. UI-independent: used by BulkFileGenerator.py.

How files are made
------------------
Every generated file is an exact copy of the template: all sheets, formatting,
column widths, number formats, formulas, merged cells, frozen panes and so on.
Only the cells you choose (column + row range on the active sheet) are changed.

Where Excel keeps a cell's text in its shared text list (sharedStrings.xml), the
new value is swapped into that list entry and the cell itself is left untouched,
so the sheet stays byte-for-byte the same and files stay the size of the template.
Other target cells are rewritten in the sheet with the new text, keeping their style.

Speed: the template is prepared once per batch, with numbered placeholders for
the TxnIDs. Each file is then made by putting that file's TxnIDs into the
placeholders and writing the .xlsx package. Unchanged parts of the package are
copied exactly as the template packed them; changed parts are packed about as
tightly as the template packed them, so file sizes stay with the template's.

ID rules (enforced by Tracker.reserve):
  - file numbers and TxnIDs are taken from the project's tracker files, counting down
  - every number is used once only; the counters are moved past the whole batch
    BEFORE any file is written, so a failed or cancelled batch never reuses numbers
  - a batch that would need a number below 1 is refused (so nothing negative ever appears)
"""
import os
import re
import shutil
import functools
import itertools
import struct
import uuid
import time
import zipfile
import zlib
from multiprocessing import Pool, cpu_count
from xml.sax.saxutils import escape as _sax_escape

_XML_BAD = re.compile("[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]")
_XML_ESC_LOOKALIKE = re.compile(r"_(x[0-9A-Fa-f]{4}_)")


def xml_escape(text):
    """Escaped for a cell's XML; characters XML can't hold are written the way Excel stores them
    (_x0001_), and text that already looks like that is protected (_x005F_x0041_)."""
    text = _XML_ESC_LOOKALIKE.sub(r"_x005F_\1", _sax_escape(text))
    return _XML_BAD.sub(lambda m: "_x%04X_" % ord(m.group()), text)

import openpyxl
from openpyxl.utils import column_index_from_string, get_column_letter

import csv_support as csvf
import txt_support as txt
import patterns as pat
import xls_support as xls
import replace_support as rsup

# --- CONFIGURATION ---
ENGINE_VERSION = 24               # BulkFileGenerator.py checks this so mismatched files are caught
MAX_PREFIX_LENGTH = 13
TXN_PREFIX_MIN, TXN_PREFIX_MAX = 9, 10
DEFAULT_COUNTER_SEED = 9999999
TXT_COUNTER_SEED = 99999999
TXT_FILENAME_TRACKER = "Txt_Formatfilename_tracker.txt"
TXT_TXNID_TRACKER = "Txt_Format_txnid_tracker.txt"
CSV_FILENAME_TRACKER = "Csv_Formatfilename_tracker.txt"
CSV_TXNID_TRACKER = "Csv_Format_txnid_tracker.txt"
PREFIX_FILENAME_TRACKER = "filename_prefixNumbercounter.txt"
PREFIX_TXNID_TRACKER = "TxnID_prefixNumberCounter.txt"
ONE_TRACKER_MARK = "one_tracker_for_all_file_types.txt"
SHARED_TXN_MARK = "txnid_counter_is_shared.txt"           # in a type's tracker folder: TxnIDs come from the shared counter
SHARED_TXN_FILE = "TxnID_Numbercounter_all_file_types.txt"  # next to the type folders, one for every file type
LOWEST_ALLOWED_NUMBER = 1          # IDs never go below 1, so no negative numbers anywhere (not even in the tracker files)

NAME_PATTERN = re.compile(r"^[a-zA-Z0-9_]+$")
DATE_PATTERN = re.compile(
    r"^(\d{2,4}[/-]\d{2}[/-]\d{2,4}|\d{2}[/-]\d{2,4}[/-]\d{2,4})$"
)

MODE_TXN = "STRING_SEQ"
MODE_FIXED = "FIXED"
MODE_TEXT = "TEXT"          # plain text, written exactly as typed (custom projects)
MODE_PATTERN = "PATTERN"    # text with {n} {file} {i} {row} {date} placeholders (custom projects)
WINDOWS_BAD_CHARS = set('\\/:*?"<>|')
WINDOWS_RESERVED = {"CON", "PRN", "AUX", "NUL", *(f"COM{i}" for i in range(1, 10)), *(f"LPT{i}" for i in range(1, 10))}

# Date formats offered in the app -> Excel number-format codes used when a date is saved
# as a real Excel date. "/" is escaped so Excel shows a slash on every PC, whatever the
# PC's regional date separator.
DATE_FORMAT_CODES = {
    "dd/mm/yyyy": r"dd\/mm\/yyyy",
    "mm/dd/yyyy": r"mm\/dd\/yyyy",
    "yyyy-mm-dd": "yyyy-mm-dd",
    "dd-mm-yyyy": "dd-mm-yyyy",
}


class DateCell:
    """A fixed date saved as a real Excel date (a number shown with a date format)."""
    __slots__ = ("serial", "fmt")

    def __init__(self, serial, fmt):
        self.serial, self.fmt = serial, fmt


def excel_serial(iso_date, date1904=False):
    """Excel's day number for a yyyy-mm-dd date."""
    import datetime
    d = datetime.date.fromisoformat(iso_date)
    base = datetime.date(1904, 1, 1) if date1904 else datetime.date(1899, 12, 30)
    return (d - base).days


# =====================================================================
# TRACKER
# =====================================================================
class TrackerError(Exception):
    pass


class _FileLock:
    """Cross-process lock so two copies of the app can't take the same numbers."""

    def __init__(self, path, timeout=30):
        self.path, self.timeout, self.fh = path, timeout, None

    def __enter__(self):
        self.fh = open(self.path, "a+")
        deadline = time.time() + self.timeout
        while True:
            try:
                if os.name == "nt":
                    import msvcrt
                    self.fh.seek(0)
                    msvcrt.locking(self.fh.fileno(), msvcrt.LK_NBLCK, 1)
                else:
                    import fcntl
                    fcntl.flock(self.fh.fileno(), fcntl.LOCK_EX | fcntl.LOCK_NB)
                return self
            except OSError:
                if time.time() > deadline:
                    self.fh.close()
                    raise TrackerError("The tracker is busy (another batch is reserving numbers). Try again.")
                time.sleep(0.1)

    def __exit__(self, *exc):
        try:
            if os.name == "nt":
                import msvcrt
                self.fh.seek(0)
                msvcrt.locking(self.fh.fileno(), msvcrt.LK_UNLCK, 1)
            else:
                import fcntl
                fcntl.flock(self.fh.fileno(), fcntl.LOCK_UN)
        finally:
            self.fh.close()


class Tracker:
    """Persists the filename counter and TxnID counter in text files."""

    def __init__(self, tracker_dir, seed=DEFAULT_COUNTER_SEED, kind="excel"):
        self.tracker_dir = tracker_dir
        self.prefix_files = None
        self.p_start = None
        if os.path.exists(os.path.join(tracker_dir, ONE_TRACKER_MARK)):
            kind = "excel"              # a project made in the app: one tracker for every file type
            self.prefix_files = (os.path.join(tracker_dir, PREFIX_FILENAME_TRACKER),
                                 os.path.join(tracker_dir, PREFIX_TXNID_TRACKER))
        if kind == "txt":
            self.filename_file = os.path.join(tracker_dir, TXT_FILENAME_TRACKER)
            self.txnid_file = os.path.join(tracker_dir, TXT_TXNID_TRACKER)
            seed = TXT_COUNTER_SEED
        elif kind == "csv":
            self.filename_file = os.path.join(tracker_dir, CSV_FILENAME_TRACKER)
            self.txnid_file = os.path.join(tracker_dir, CSV_TXNID_TRACKER)
            seed = TXT_COUNTER_SEED
        else:
            self.filename_file = os.path.join(tracker_dir, "filename_Numbercounter.txt")
            self.txnid_file = os.path.join(tracker_dir, "TxnID_columnNumberCounter.txt")
        self.lock_file = os.path.join(tracker_dir, ".tracker.lock")
        if os.path.exists(os.path.join(tracker_dir, SHARED_TXN_MARK)):
            parent = os.path.dirname(os.path.abspath(tracker_dir))
            self.txnid_file = os.path.join(parent, SHARED_TXN_FILE)
            self.lock_file = os.path.join(parent, ".tracker.lock")
            if not os.path.exists(self.txnid_file):
                self._write(self.txnid_file, DEFAULT_COUNTER_SEED)
        os.makedirs(tracker_dir, exist_ok=True)
        for path in (self.filename_file, self.txnid_file) + (self.prefix_files or ()):
            if not os.path.exists(path):
                self._write(path, seed)

    @staticmethod
    def _read(path):
        try:
            with open(path, "r") as f:
                text = f.read().strip()
            return int(text)
        except (ValueError, OSError):
            raise TrackerError(f"Tracker file is unreadable or not a whole number: {path}")

    @staticmethod
    def _write(path, value):
        # write to a temp file then swap it in, so a crash can't leave an empty counter
        tmp = path + ".tmp"
        with open(tmp, "w") as f:
            f.write(str(value))
            f.flush()
            os.fsync(f.fileno())
        os.replace(tmp, path)

    def peek(self):
        """Current counters without changing them: (next file number, next TxnID number)."""
        return self._read(self.filename_file), self._read(self.txnid_file)

    def peek_prefix(self):
        """Prefix counters (your own projects): (next prefix file number, next prefix number)."""
        if not self.prefix_files:
            raise TrackerError("Prefix numbers need a project made with 'Create a project'.")
        return self._read(self.prefix_files[0]), self._read(self.prefix_files[1])

    def reserve(self, n_files, txn_per_file, file_numbers=True, txn_total=None, p_total=0, prefix_file_numbers=False):
        """
        Reserves numbers for a whole batch and moves the counters past it
        before anything is generated. Returns (file_numbers, txn_start); the first prefix
        number (when p_total) is left in self.p_start.
        file_numbers=False: only TxnIDs are needed (files keep their names).
        prefix_file_numbers: file numbers come from the prefix file tracker.
        Raises TrackerError if the batch would go below LOWEST_ALLOWED_NUMBER.
        """
        with _FileLock(self.lock_file):
            fn_next, txn_next = self.peek()
            pfn_next, ptxn_next = self.peek_prefix() if (p_total or (file_numbers and prefix_file_numbers)) else (None, None)
            fn_from = pfn_next if prefix_file_numbers and file_numbers else fn_next
            # file numbers only matter when files get new names
            need = n_files * txn_per_file if txn_total is None else txn_total
            errors = check_capacity(fn_from if file_numbers else 10 ** 12, txn_next, n_files, 0)
            if need and txn_next - need + 1 < LOWEST_ALLOWED_NUMBER:
                errors.append(f"This batch needs {need:,} TxnIDs but only "
                              f"{max(0, txn_next - LOWEST_ALLOWED_NUMBER + 1):,} are left (next is {txn_next}).")
            if p_total and ptxn_next - p_total + 1 < LOWEST_ALLOWED_NUMBER:
                errors.append(f"This batch needs {p_total:,} prefix numbers but only "
                              f"{max(0, ptxn_next - LOWEST_ALLOWED_NUMBER + 1):,} are left (next is {ptxn_next}).")
            if errors:
                raise TrackerError(" ".join(errors))
            if file_numbers:
                self._write(self.prefix_files[0] if prefix_file_numbers else self.filename_file, fn_from - n_files)
            self._write(self.txnid_file, txn_next - need)
            if p_total:
                self._write(self.prefix_files[1], ptxn_next - p_total)
        self.p_start = ptxn_next if p_total else None
        return ([fn_from - i for i in range(n_files)] if file_numbers else []), txn_next


def prefix_capacity(tracker, need):
    """The no-negative-numbers rule for prefix numbers (your own projects)."""
    if not need:
        return []
    p_next = tracker.peek_prefix()[1]
    if p_next - need + 1 < LOWEST_ALLOWED_NUMBER:
        return [f"This batch needs {need:,} prefix numbers but only "
                f"{max(0, p_next - LOWEST_ALLOWED_NUMBER + 1):,} are left (next is {p_next})."]
    return []


def check_capacity(fn_next, txn_next, n_files, txn_per_file):
    """The no-negative-numbers rule. Used by Tracker.reserve and by the UI before Generate."""
    errors = []
    if fn_next - n_files + 1 < LOWEST_ALLOWED_NUMBER:
        errors.append(f"Only {max(0, fn_next - LOWEST_ALLOWED_NUMBER + 1):,} file numbers are left "
                      f"(next is {fn_next}); numbers can't go below {LOWEST_ALLOWED_NUMBER}.")
    need = n_files * txn_per_file
    if need and txn_next - need + 1 < LOWEST_ALLOWED_NUMBER:
        errors.append(f"This batch needs {need:,} TxnIDs but only "
                      f"{max(0, txn_next - LOWEST_ALLOWED_NUMBER + 1):,} are left (next is {txn_next}).")
    return errors


# =====================================================================
# VALIDATION
# =====================================================================
def validate_name(value, max_len=MAX_PREFIX_LENGTH, min_len=1):
    """Returns an error string, or None if valid."""
    if not value or len(value) < min_len or len(value) > max_len:
        if min_len > 1:
            return f"Must be {min_len}-{max_len} characters."
        return f"Must be between 1 and {max_len} characters."
    if not NAME_PATTERN.match(value):
        return "No special characters allowed (except underscore '_')."
    return None


def validate_column_letter(value):
    if not value or not value.isalpha() or not value.isascii():
        return "Column must contain letters only (e.g. A, B, AA)."
    try:
        idx = column_index_from_string(value.upper())
    except ValueError:
        return "Not a valid Excel column."
    if idx > 16384:
        return "Column is beyond Excel's limit (XFD)."
    return None


def validate_date_string(value):
    if not DATE_PATTERN.match(value or ""):
        return "Invalid date format. Use dd/mm/yyyy, mm/dd/yyyy or yyyy-mm-dd."
    return None


_NAME_LOOKALIKES = {"\\": "\uff3c", "/": "\uff0f", ":": "\uff1a", "*": "\uff0a", "?": "\uff1f", '"': "\uff02",
                    "<": "\uff1c", ">": "\uff1e", "|": "\uff5c"}


def safe_name(value):
    """Any text as a Windows file or folder name: the 9 characters Windows can't store become
    their full-width look-alikes (: -> \uff1a), tabs and line breaks become spaces, a name ending in
    a dot or space keeps it as a look-alike, and reserved names (CON, NUL ...) get a _ added."""
    out = "".join(_NAME_LOOKALIKES.get(c, " " if ord(c) < 32 else c) for c in str(value))
    if out.endswith("."):
        out = out[:-1] + "\uff0e"
    if out.endswith(" "):
        out = out.rstrip(" ") + "\u00a0" * (len(out) - len(out.rstrip(" ")))
    stem = out.split(".")[0]
    if stem.upper() in WINDOWS_RESERVED:
        out = stem + "_" + out[len(stem):]
    return out


def validate_windows_name(value, what="File name"):
    """Only what Windows itself refuses in a file or folder name; no length limit."""
    bad = sorted({c for c in value if c in WINDOWS_BAD_CHARS or ord(c) < 32})
    if bad:
        shown = " ".join("tab/line break" if ord(c) < 32 else c for c in bad)
        return f"{what} can't contain {shown} (Windows doesn't allow these in names)."
    if value != value.rstrip(" ."):
        return f"{what} can't end with a space or a dot (Windows removes them)."
    if value.split(".")[0].upper() in WINDOWS_RESERVED:
        return f"{what} can't be {value.split('.')[0]} (a name Windows reserves)."
    return None


def naming_spec(naming):
    """File naming: a Netpay-style prefix (text) or
    {"mode": "unique"|"same", "name": text, "number": "suffix"|"prefix"}.
    number: which tracker unique names take their number from, and (without {file}) where it goes."""
    if isinstance(naming, dict):
        mode = "same" if naming.get("mode") == "same" else "unique"
        number = naming.get("number") if naming.get("number") in ("prefix", "format") else "suffix"
        rg = naming.get("range") if mode == "unique" else None
        try:
            pad = max(0, min(30, int(naming.get("pad") or 0)))
        except (TypeError, ValueError):
            pad = 0
        return {"mode": mode, "name": str(naming.get("name") or ""), "free": True, "number": number,
                "range": (int(rg["start"]), int(rg["end"])) if rg else None,
                "pad": pad, "sep": str(naming.get("sep") or "")}
    p = str(naming or "")
    return {"mode": "unique", "name": p if p.endswith("_") else p + "_", "free": False, "number": "suffix",
            "range": None, "pad": 0, "sep": ""}


def prefix_file_numbers(naming):
    spec = naming_spec(naming)
    return spec["free"] and spec["mode"] == "unique" and spec["number"] == "prefix" and not spec["range"]


def range_file_numbers(naming, n_files):
    """File numbers from the name's own Start/End numbers (your own projects), else None."""
    spec = naming_spec(naming)
    if not spec["range"]:
        return None
    start, end = spec["range"]
    if n_files > pat.range_size(start, end):
        raise TemplateError(f"{n_files:,} files need {n_files:,} numbers but {start} to {end} has only "
                            f"{pat.range_size(start, end):,}. Change the file name's Start or End number.")
    step = pat.range_step(start, end)
    return [start + i * step for i in range(n_files)]


RANGE_RE = re.compile(r"^[0-9]{1,15}$")


def range_error(rg, what):
    """Start and End numbers: whole numbers of 0 or more, digits only."""
    if not isinstance(rg, dict):
        return f"{what}: type a Start and an End number."
    for key in ("start", "end"):
        v = str(rg.get(key, "")).strip()
        if not v:
            return f"{what}: type the {key.title()} number."
        if not RANGE_RE.match(v):
            return f"{what}: the {key.title()} number must be a whole number of 0 or more, digits only."
    return None


def _pad_numbers(pattern, pad):
    """{n} and {p} written without their own padding get the rule's padding."""
    return re.sub(r"(?<!\{)\{([np])\}(?!\})", lambda m: "{%s:%d}" % (m.group(1), pad), pattern)


def number_position(update):
    """Your own projects: text + number rules become patterns. With Start/End numbers the
    number counts from Start to End ({n} in the rule's pattern); without, a number before the
    text comes from the prefix tracker ({p})."""
    rg = update.get("range") if update.get("txt") else (update.get("logic") or {}).get("range")
    where = update if update.get("txt") else (update.get("logic") or {})
    if rg or where.get("source") == "file":
        try:
            pad = max(0, min(30, int(where.get("pad") or 0)))
        except (TypeError, ValueError):
            pad = 0
        sep = pat.literal(where.get("sep") or "")
        token = ("{file:%d}" % pad if pad else "{file}") if where.get("source") == "file" else ("{n:%d}" % pad if pad else "{n}")
        if update.get("txt"):
            if update.get("type") == "txn":
                text = pat.literal(update.get("prefix") or "")
                value = token + sep + text if update.get("number_at") == "start" else text + sep + token
                return {**update, "type": "pattern", "value": value}
            if update.get("type") == "pattern" and pad:
                return {**update, "value": _pad_numbers(update.get("value") or "", pad)}
            return update
        logic = update.get("logic") or {}
        if logic.get("mode") == MODE_TXN:
            text = pat.literal(logic.get("txn_prefix") or "")
            pattern = token + sep + text if logic.get("number_at") == "start" else text + sep + token
            return {**update, "logic": {**logic, "mode": MODE_PATTERN, "pattern": pattern}}
        if logic.get("mode") == MODE_PATTERN and pad:
            return {**update, "logic": {**logic, "pattern": _pad_numbers(logic.get("pattern") or "", pad)}}
        return update
    if update.get("txt"):
        if update.get("type") != "txn" or update.get("number_at") != "start":
            return update
        text = str(update.get("prefix") or "")
        width = (int(update["col_to"]) - int(update["col_from"]) + 1 if update.get("keep_width")
                 else update.get("width"))
        try:
            pad = max(int(width) - len(text), 0) if width else 0
        except (TypeError, ValueError):
            pad = 0
        return {**update, "type": "pattern", "value": ("{p:%d}" % pad if pad else "{p}") + pat.literal(text)}
    logic = update.get("logic") or {}
    if logic.get("mode") != MODE_TXN or logic.get("number_at") != "start":
        return update
    return {**update, "logic": {**logic, "mode": MODE_PATTERN,
                                "pattern": "{p}" + pat.literal(logic.get("txn_prefix") or "")}}


def validate_naming(naming):
    spec = naming_spec(naming)
    if spec["mode"] == "same" and not spec["name"].strip():
        return "Type the file name to use for every file."
    try:
        sample = planned_names(naming, 1, [""], [1])[0]
    except pat.PatternError as e:
        return str(e)
    return None


def planned_names(naming, n, extensions, fn_numbers=None):
    """Relative output names for n files. In your own projects the name can be a pattern
    ({file} {i} {date}). Unique: the file number goes where {file} is, or at the end. Same:
    if several files end up with one name, each goes in its own subfolder 1, 2, 3..."""
    spec = naming_spec(naming)
    if not spec["free"]:
        return [f"{spec['name']}{fn_numbers[i]}{extensions[i]}" for i in range(n)]
    name = spec["name"]
    if spec["mode"] == "same":
        names = [safe_name(pat.file_name(name, i + 1, i + 1) + extensions[i]) for i in range(n)]
        if len({x.lower() for x in names}) == n:
            return names
        return [os.path.join(str(i + 1), names[i]) for i in range(n)]
    pad, sep = spec["pad"], spec["sep"]
    if pat.uses(name, "file"):
        if pad:
            name = re.sub(r"(?<!\{)\{file\}(?!\})", "{file:%d}" % pad, name)
        return [safe_name(pat.file_name(name, fn_numbers[i], i + 1) + extensions[i]) for i in range(n)]
    num = [str(fn_numbers[i]).zfill(pad) for i in range(n)]
    if spec["number"] == "prefix":
        return [safe_name(num[i] + sep + pat.file_name(name, fn_numbers[i], i + 1) + extensions[i]) for i in range(n)]
    return [safe_name(pat.file_name(name, fn_numbers[i], i + 1) + sep + num[i] + extensions[i]) for i in range(n)]


def validate_updates(updates, free=False):
    """Returns a list of error strings across all column rules.
    free=True (custom projects): any TxnID prefix, and plain text values are allowed."""
    errors = []
    seen = set()
    for i, up in enumerate(updates, start=1):
        tag = f"Column rule {i}"
        col = str(up.get("col", "")).strip()
        err = validate_column_letter(col)
        if err:
            errors.append(f"{tag}: {err}")
        elif col.upper() in seen:
            errors.append(f"{tag}: column {col.upper()} is used more than once.")
        else:
            seen.add(col.upper())
        try:
            start, end = int(up["start"]), int(up["end"])
        except (TypeError, ValueError, KeyError):
            errors.append(f"{tag}: rows must be positive whole numbers.")
        else:
            if start < 1 or end < 1:
                errors.append(f"{tag}: rows must be positive whole numbers.")
            elif start > end:
                errors.append(f"{tag}: start row is after end row.")
            elif end > 1048576:
                errors.append(f"{tag}: end row is beyond Excel's last row (1048576).")
        logic = up.get("logic") or {}
        if logic.get("mode") == MODE_TXN and free:
            pass
        elif logic.get("mode") == MODE_TEXT:
            if not free:
                errors.append(f"{tag}: plain text is available in your own projects (Create a project).")
        elif logic.get("mode") == MODE_PATTERN:
            if not free:
                errors.append(f"{tag}: patterns are available in your own projects (Create a project).")
            else:
                err = pat.validate(logic.get("pattern", ""))
                if err:
                    errors.append(f"{tag}: pattern: {err}")
        elif logic.get("mode") == MODE_TXN:
            err = validate_name(logic.get("txn_prefix", ""), TXN_PREFIX_MAX, TXN_PREFIX_MIN)
            if err:
                errors.append(f"{tag}: TxnID prefix: {err}")
        elif logic.get("mode") == MODE_FIXED:
            err = validate_date_string(logic.get("value", ""))
            if err:
                errors.append(f"{tag}: {err}")
            as_text = logic.get("as_text")
            if as_text not in (True, False):
                errors.append(f"{tag}: choose whether the date is saved as text or as an Excel date.")
            elif as_text is False:
                if logic.get("fmt") not in DATE_FORMAT_CODES:
                    errors.append(f"{tag}: choose a date format.")
                try:
                    excel_serial(str(logic.get("iso", "")))
                except ValueError:
                    errors.append(f"{tag}: the date isn't a valid calendar date.")
        else:
            errors.append(f"{tag}: choose an update logic.")
    return errors


def txn_prefix_of(logic):
    """Netpay: prefix + "_" + number. Custom projects: exactly the prefix typed, then the number."""
    if logic.get("free"):
        return str(logic.get("txn_prefix") or "")
    return str(logic.get("txn_prefix") or "").rstrip("_") + "_"


def txn_ids_per_file(updates, prefix=False):
    """How many TxnIDs (prefix=True: prefix numbers) one generated file consumes."""
    def takes(up):
        if rule_range(up):
            return False
        if up["logic"]["mode"] == MODE_PATTERN:
            return pat.n_roles(up["logic"].get("pattern", ""))[1 if prefix else 0]
        return up["logic"]["mode"] == MODE_TXN and not prefix
    return sum(int(up["end"]) - int(up["start"]) + 1 for up in updates if takes(up))


def file_numbers_next(tracker, naming):
    """The next file number for this naming: from the prefix file tracker if the name starts with {file}."""
    if naming_spec(naming)["range"]:
        return 10 ** 12          # the name's own Start/End numbers are checked separately
    return tracker.peek_prefix()[0] if prefix_file_numbers(naming) else tracker.peek()[0]


# =====================================================================
# TEMPLATE PREVIEW (for the UI)
# =====================================================================
def is_xls_path(path):
    return str(path).lower().endswith(".xls")


PLAIN_TEXT_EXTENSIONS = (".txt", ".dat", ".in")
ANY_FILE = "*"                                  # "Other": any file, edited by line and column
CUSTOM_ONLY_EXTENSIONS = (".dat", ".in", ANY_FILE)
STANDARD_EXTENSIONS = (".xlsx", ".xls", ".txt", ".csv")
EXCEL_EXTENSIONS = (".xlsx", ".xls", ".xlsm", ".xlsb")
MEDIA_EXTENSIONS = frozenset((
    ".jpg", ".jpeg", ".jpe", ".jfif", ".png", ".gif", ".bmp", ".dib", ".tif", ".tiff", ".webp", ".heic", ".heif",
    ".avif", ".svg", ".svgz", ".ico", ".icns", ".psd", ".raw", ".cr2", ".cr3", ".nef", ".arw", ".dng", ".orf", ".rw2",
    ".mp4", ".m4v", ".mov", ".avi", ".mkv", ".wmv", ".flv", ".webm", ".mpg", ".mpeg", ".m2ts", ".mts", ".ts",
    ".3gp", ".3g2", ".ogv", ".vob", ".rm", ".rmvb", ".asf",
    ".mp3", ".wav", ".aac", ".flac", ".ogg", ".oga", ".opus", ".m4a", ".wma", ".aif", ".aiff", ".amr", ".mid",
    ".midi", ".ape", ".alac", ".mka", ".ra"))
_MEDIA_MAGIC = (b"\x89PNG", b"\xff\xd8\xff", b"GIF87a", b"GIF89a", b"II*\x00", b"MM\x00*", b"ID3", b"OggS", b"fLaC",
                b"\x1aE\xdf\xa3", b"\x00\x00\x01\xba", b"\x00\x00\x01\xb3", b"0&\xb2u\x8ef\xcf\x11")


def is_media_file(path):
    """Images, video and audio (by extension, or by the first bytes for renamed files)."""
    if os.path.splitext(str(path))[1].lower() in MEDIA_EXTENSIONS:
        return True
    try:
        with open(path, "rb") as f:
            head = f.read(16)
    except OSError:
        return False
    return (head.startswith(_MEDIA_MAGIC)
            or (head[:2] == b"BM" and head[6:10] == b"\x00\x00\x00\x00")
            or (head[:4] == b"RIFF" and head[8:12] in (b"WAVE", b"AVI ", b"WEBP"))
            or head[4:8] == b"ftyp")


def other_file_error(name):
    """Why a file can't be used with "Other" (None if it can)."""
    x = os.path.splitext(str(name))[1].lower()
    if x in EXCEL_EXTENSIONS:
        return f"This is an Excel file ({x}). Choose {x if x in ('.xlsx', '.xls') else '.xlsx'} in step 3 instead of Other."
    if x == ".csv":
        return "This is a .csv file. Choose .csv in step 3 instead of Other."
    return None


def is_txt_path(path):
    """Edited by line and column: .txt, and for your own projects .dat, .in and any other file
    ("Other"). Excel and .csv files are handled by their own code."""
    x = str(path).lower()
    return not x.endswith(EXCEL_EXTENSIONS) and not x.endswith(".csv")


def is_csv_path(path):
    return str(path).lower().endswith(".csv")


def is_text_path(path):
    return is_txt_path(path) or is_csv_path(path)


def text_module(path):
    """txt_support for .txt/.dat/.in (fixed columns), csv_support for .csv (fields)."""
    return csvf if is_csv_path(path) else txt


def tracker_kind(extension_or_path):
    x = str(extension_or_path).lower()
    return "csv" if x.endswith(".csv") else "excel" if x.endswith(EXCEL_EXTENSIONS) else "txt"


def txt_rules(updates):
    """The .txt selections sent by the page: updates = [{"txt": True, line/col range, type, ...}]."""
    rules = [u for u in (updates or []) if u.get("txt")]
    if not rules:
        raise TemplateError("Select at least one part of the template to change.")
    return rules


def validate_txt(updates, txn_next=None, path=".txt"):
    try:
        return text_module(path).validate_rules(txt_rules(updates), txn_next)
    except TemplateError as e:
        return [str(e)]


def txt_slots(path, updates, prefix=False):
    mod = text_module(path)
    return mod.count_slots(mod.read_text(path), txt_rules(updates), prefix)


def _xls_call(fn, *args, **kw):
    """Runs an .xls function, turning its errors into TemplateError messages."""
    try:
        return fn(*args, **kw)
    except xls.XlsError as e:
        raise TemplateError(str(e))
    except (struct.error, IndexError, KeyError, UnicodeDecodeError, StopIteration):
        raise TemplateError("This .xls file couldn't be read (it may be damaged). "
                            "Open it in Excel, save it again as 'Excel 97-2003 Workbook (*.xls)' and retry.")


def check_template(path):
    """Makes sure the exact-copy engine can use this file (raises TemplateError if not)."""
    if is_text_path(path):
        mod = text_module(path)
        try:
            mod.view(mod.read_text(path), 1, 1)
        except (txt.TxtError, csvf.CsvError) as e:
            raise TemplateError(str(e))
        return
    if is_xls_path(path):
        with open(path, "rb") as f:
            data = f.read()

        def _check():
            cf = xls.CompoundFile(data)
            stream, _ = cf.read_stream(cf.workbook_index())
            wb = xls.Workbook(stream)
            if not wb.sst_range or wb.extsst_index is None:
                raise xls.XlsError("This .xls file has no shared text list (it was not saved by Excel). "
                                   "Open it in Excel and save it again, then use it as the template.")
            wb.sheet_bounds(wb.active_sheet())
        _xls_call(_check)
    else:
        load_template_package(path)


def preview_template(template_path, rows=8):
    """Quick read for the UI: (first rows as strings, (max_row, max_col), active sheet name)."""
    if is_xls_path(template_path):
        return _xls_call(xls.preview, template_path, rows)
    wb = openpyxl.load_workbook(template_path, data_only=True, read_only=True)
    ws = wb.active
    data = []
    def shown(v):
        if v is None:
            return ""
        if hasattr(v, "hour") and hasattr(v, "date") and (v.hour, v.minute, v.second) == (0, 0, 0):
            return v.date().isoformat()          # a real Excel date: show just the date
        return str(v)

    for r in ws.iter_rows(min_row=1, max_row=rows, values_only=True):
        data.append([shown(v) for v in r])
    dims = (ws.max_row or 0, ws.max_column or 0)
    name = ws.title
    wb.close()
    return data, dims, name


# =====================================================================
# TEMPLATE PACKAGE: find the active sheet and patch only the target cells
# =====================================================================
_TOKEN_OPEN, _TOKEN_CLOSE = pat.OPEN, pat.CLOSE
_TOKEN_RE = pat.MARK_RE

_ROW_RE = re.compile(r"<row\b(?P<attrs>[^>]*?)(?:/>|>(?P<body>.*?)</row>)", re.S)
_CELL_RE = re.compile(r"<c\b(?P<attrs>[^>]*?)(?:/>|>(?P<body>.*?)</c>)", re.S)
_R_ATTR = re.compile(r'\sr="([A-Z]+)?(\d+)"')
_ROW_R_ATTR = re.compile(r'\sr="(\d+)"')
_S_ATTR = re.compile(r'\ss="(\d+)"')
_SPANS_ATTR = re.compile(r'\sspans="[^"]*"')
_F_TAG = re.compile(r"<f\b([^>]*?)/?>")
_ANY_CELL = re.compile(r"<c[\s>/]")


class TemplateError(Exception):
    pass


def _col_letters_to_index0(letters):
    return column_index_from_string(letters) - 1


def _resolve_target(base_dir, target):
    if target.startswith("/"):
        return target.lstrip("/")
    parts = (base_dir + "/" + target).split("/") if base_dir else target.split("/")
    out = []
    for p in parts:
        if p in ("", "."):
            continue
        if p == "..":
            if out:
                out.pop()
        else:
            out.append(p)
    return "/".join(out)


def _rels_map(xml):
    rels = {}
    for tag in re.findall(r"<Relationship\b[^>]*?/?>", xml):
        rid = re.search(r'\sId="([^"]+)"', tag)
        tgt = re.search(r'\sTarget="([^"]+)"', tag)
        if rid and tgt:
            rels[rid.group(1)] = (tgt.group(1), tag)
    return rels


def load_template_package(template_path):
    """Reads the .xlsx package. Returns (entries, sheet_part, sheet_name)
    where entries is an ordered list of (name, bytes)."""
    try:
        with zipfile.ZipFile(template_path) as zf:
            entries = [(i.filename, zf.read(i.filename)) for i in zf.infolist() if not i.is_dir()]
    except zipfile.BadZipFile:
        raise TemplateError("This isn't a valid .xlsx file (it may be an older .xls, damaged, or password-protected).")
    names = {n: d for n, d in entries}

    root_rels = _rels_map(names.get("_rels/.rels", b"").decode("utf-8"))
    wb_part = "xl/workbook.xml"
    for _rid, (tgt, tag) in root_rels.items():
        typ = re.search(r'\sType="([^"]+)"', tag)
        if typ and typ.group(1).endswith("/officeDocument"):
            wb_part = _resolve_target("", tgt)
    if wb_part not in names:
        raise TemplateError("Couldn't find the workbook inside the template.")
    wb_xml = names[wb_part].decode("utf-8")
    wb_dir = wb_part.rsplit("/", 1)[0] if "/" in wb_part else ""
    wb_rels_part = (wb_dir + "/" if wb_dir else "") + "_rels/" + wb_part.rsplit("/", 1)[-1] + ".rels"
    wb_rels = _rels_map(names.get(wb_rels_part, b"").decode("utf-8"))

    sheets = re.findall(r"<sheet\b[^>]*?/?>", wb_xml)
    if not sheets:
        raise TemplateError("The template has no sheets.")
    m = re.search(r'<workbookView\b[^>]*\sactiveTab="(\d+)"', wb_xml)
    active = int(m.group(1)) if m else 0
    if active >= len(sheets):
        active = 0
    tag = sheets[active]
    rid = re.search(r'\s(?:\w+:)?id="([^"]+)"', tag)
    name = re.search(r'\sname="([^"]*)"', tag)
    if not rid or rid.group(1) not in wb_rels:
        raise TemplateError("Couldn't locate the active sheet inside the template.")
    sheet_part = _resolve_target(wb_dir, wb_rels[rid.group(1)][0])
    if sheet_part not in names:
        raise TemplateError("The active sheet's data is missing from the template.")
    if "chartsheet" in sheet_part:
        raise TemplateError("The active sheet is a chart, not a worksheet. Save the template with a data sheet selected.")
    return entries, sheet_part, (name.group(1) if name else "Sheet")


_FORMULA_RE = re.compile(rb"<f[\s>/]")
_CALCPR_RE = re.compile(r"<calcPr\b[^>]*?/?>")
_CALCPR_AFTER = re.compile(r"<(oleSize|customWorkbookViews|pivotCaches|smartTagPr|smartTagTypes|webPublishing|"
                           r"fileRecoveryPr|webPublishObjects|extLst)\b|</workbook>")


def _recalc_on_open(entries):
    """A workbook with formulas gets fullCalcOnLoad, so Excel recalculates every formula when a
    generated file is opened and no formula shows a result worked out from the template's
    old values. Workbooks without formulas are left exactly as they are."""
    if not any(n.startswith("xl/worksheets/") and _FORMULA_RE.search(d) for n, d in entries):
        return entries
    out = []
    for name, data in entries:
        if name == "xl/workbook.xml":
            xml = data.decode("utf-8")
            m = _CALCPR_RE.search(xml)
            if m:
                tag = m.group(0)
                if re.search(r'\sfullCalcOnLoad="(1|true)"', tag):
                    out.append((name, data))
                    continue
                tag2 = re.sub(r'\sfullCalcOnLoad="[^"]*"', "", tag)
                tag2 = tag2[:len("<calcPr")] + ' fullCalcOnLoad="1"' + tag2[len("<calcPr"):]
                xml = xml[:m.start()] + tag2 + xml[m.end():]
            else:
                a = _CALCPR_AFTER.search(xml)
                if a:
                    xml = xml[:a.start()] + '<calcPr fullCalcOnLoad="1"/>' + xml[a.start():]
            data = xml.encode("utf-8")
        out.append((name, data))
    return out


def _drop_calc_chain(entries):
    """Removes calcChain.xml and its references; Excel rebuilds it silently.
    Needed because replaced cells may have held formulas."""
    calc = {n for n, _ in entries if n.endswith("calcChain.xml")}
    if not calc:
        return entries
    out = []
    for n, d in entries:
        if n in calc:
            continue
        if n == "[Content_Types].xml" or n.endswith(".rels"):
            text = d.decode("utf-8")
            text = re.sub(r"<Override\b[^>]*calcChain\.xml[^>]*/>", "", text)
            text = re.sub(r"<Relationship\b[^>]*calcChain\.xml[^>]*/>", "", text)
            d = text.encode("utf-8")
        out.append((n, d))
    return out


def _cols_styles(xml):
    """Column default styles from <cols>: {col0: s}."""
    styles = {}
    for tag in re.findall(r"<col\b[^>]*?/?>", xml):
        mn = re.search(r'\smin="(\d+)"', tag)
        mx = re.search(r'\smax="(\d+)"', tag)
        st = re.search(r'\sstyle="(\d+)"', tag)
        if mn and mx and st and st.group(1) != "0":
            for c in range(int(mn.group(1)), min(int(mx.group(1)), 16384) + 1):
                styles[c - 1] = st.group(1)
    return styles


def patch_sheet_xml(xml, targets, replaced_sst=None, stats=None, date_style=None):
    """
    targets: {row_number(1-based): {col0: text}}. Replaces / creates exactly those
    cells as text, keeping each cell's existing style. Everything else in the
    sheet is left byte-for-byte as it was.
    replaced_sst: optional dict, filled with {shared-text index: times replaced}
    for replaced cells whose old value lived in the workbook's shared text list.
    """
    if _TOKEN_OPEN in xml:
        raise TemplateError("The template contains an unsupported special character.")
    m = re.search(r"<sheetData\b[^>]*?(/>|>)", xml)
    if not m:
        raise TemplateError("The active sheet has no cell data section.")
    if m.group(1) == "/>":
        head, body, tail = xml[:m.start()] + "<sheetData>", "", "</sheetData>" + xml[m.end():]
    else:
        end = xml.index("</sheetData>", m.end())
        head, body, tail = xml[:m.end()], xml[m.end():end], xml[end:]

    col_styles = _cols_styles(head)
    replaced_shared_masters = set()

    def new_cell(col0, rnum, style, text):
        ref = f"{get_column_letter(col0 + 1)}{rnum}"
        if isinstance(text, DateCell):        # real Excel date: a number with a date format
            return f'<c r="{ref}" s="{date_style(style, text.fmt)}"><v>{text.serial}</v></c>'
        s = f' s="{style}"' if style else ""
        return f'<c r="{ref}"{s} t="inlineStr"><is><t>{text}</t></is></c>'

    def row_default_style(attrs):
        if re.search(r'\scustomFormat="(1|true)"', attrs):
            s = _S_ATTR.search(attrs)
            if s:
                return s.group(1)
        return None

    def replacement(col0, rnum, old, text, rstyle):
        """The new cell for a target. Keeps the old cell's style and notes what it held."""
        if old is not None:
            old_m = _CELL_RE.match(old)
            s = _S_ATTR.search(old_m.group("attrs"))
            style = s.group(1) if s else None
            if replaced_sst is not None and re.search(r'\st="s"', old_m.group("attrs")):
                v = re.search(r"<v>(\d+)</v>", old_m.group("body") or "")
                if v:
                    replaced_sst[v.group(1)] = replaced_sst.get(v.group(1), 0) + 1
            if stats is not None and "<f" in (old_m.group("body") or ""):
                stats["formula_replaced"] = True
            for fm in _F_TAG.finditer(old):
                fattrs = fm.group(1) or ""
                if 't="shared"' in fattrs and " ref=" in fattrs:
                    si = re.search(r'\ssi="(\d+)"', fattrs)
                    if si:
                        replaced_shared_masters.add(si.group(1))
        else:
            style = rstyle or col_styles.get(col0)
        return new_cell(col0, rnum, style, text)

    def build_row(rnum, attrs, row_body, row_targets):
        body = row_body or ""
        rstyle = row_default_style(attrs)

        # Fast path: every cell carries its reference and every target cell already
        # exists, so only those cells are swapped and the rest of the row is kept as is.
        if body and len(_ANY_CELL.findall(body)) == body.count('<c r="'):
            spans = []
            for col0, text in row_targets.items():
                i = body.find(f'<c r="{get_column_letter(col0 + 1)}{rnum}"')
                cm = _CELL_RE.match(body, i) if i >= 0 else None
                if cm is None:
                    spans = None
                    break
                spans.append((cm.start(), cm.end(), replacement(col0, rnum, cm.group(0), text, rstyle)))
            if spans is not None:
                spans.sort()
                out, p = [], 0
                for a, b, cell in spans:
                    out.append(body[p:a])
                    out.append(cell)
                    p = b
                out.append(body[p:])
                return f"<row{_SPANS_ATTR.sub('', attrs)}>" + "".join(out) + "</row>"

        # General path: take the row apart, set the targets, put it back in column order.
        cells = {}
        rest = []
        p = 0
        last_c = -1
        for cm in _CELL_RE.finditer(body):
            rest.append(body[p:cm.start()])
            p = cm.end()
            ref = _R_ATTR.search(cm.group("attrs"))
            if ref and ref.group(1):
                col0 = _col_letters_to_index0(ref.group(1))
                cell_xml = cm.group(0)
            else:  # cell without a reference: its position follows the previous cell
                col0 = last_c + 1
                cell_xml = f'<c r="{get_column_letter(col0 + 1)}{rnum}"' + cm.group(0)[2:]
            last_c = col0
            cells[col0] = cell_xml
        rest.append(body[p:])
        for col0, text in row_targets.items():
            cells[col0] = replacement(col0, rnum, cells.get(col0), text, rstyle)

        attrs = _SPANS_ATTR.sub("", attrs)
        extra = "".join(x for x in rest if x.strip())
        return f"<row{attrs}>" + "".join(cells[c] for c in sorted(cells)) + extra + "</row>"

    pending = sorted(targets)
    pi = 0
    out = [head]
    pos = 0
    last_r = 0
    max_row_seen = 0
    for rm in _ROW_RE.finditer(body):
        out.append(body[pos:rm.start()])
        pos = rm.end()
        attrs = rm.group("attrs")
        ra = _ROW_R_ATTR.search(attrs)
        rnum = int(ra.group(1)) if ra else last_r + 1
        last_r = rnum
        max_row_seen = max(max_row_seen, rnum)
        while pi < len(pending) and pending[pi] < rnum:
            out.append(build_row(pending[pi], f' r="{pending[pi]}"', "", targets[pending[pi]]))
            pi += 1
        if pi < len(pending) and pending[pi] == rnum:
            if not ra:
                attrs = f' r="{rnum}"' + attrs
            out.append(build_row(rnum, attrs, rm.group("body"), targets[rnum]))
            pi += 1
        else:
            out.append(rm.group(0))
    out.append(body[pos:])
    while pi < len(pending):
        out.append(build_row(pending[pi], f' r="{pending[pi]}"', "", targets[pending[pi]]))
        pi += 1
    out.append(tail)
    new_xml = "".join(out)

    # A replaced cell may have been the "master" of a formula shared with other cells.
    for si in replaced_shared_masters:
        if re.search(rf'<f\b[^>]*\ssi="{si}"', new_xml):
            raise TemplateError(
                "One of the columns you're updating holds a formula that other cells share. "
                "Clear that column in the template (or pick a different column) and try again."
            )

    # Extend the sheet's size marker if we wrote outside it.
    if targets:
        max_row = max(max(targets), max_row_seen)
        max_col0 = max(max(cols) for cols in targets.values())
        dm = re.search(r'<dimension\s+ref="([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?"\s*/>', new_xml)
        if dm:
            c1, r1 = dm.group(1), int(dm.group(2))
            c2 = dm.group(3) or c1
            r2 = int(dm.group(4) or r1)
            c2i = max(_col_letters_to_index0(c2), max_col0)
            r2 = max(r2, max_row)
            new_ref = f'<dimension ref="{c1}{r1}:{get_column_letter(c2i + 1)}{r2}"/>'
            new_xml = new_xml[:dm.start()] + new_ref + new_xml[dm.end():]
    return new_xml


class _StyleEditor:
    """Adds cell styles for real Excel dates. Each new style is a copy of the cell's own
    style (font, fill, border, alignment kept) with the chosen date format, and without
    the "text" apostrophe flag. Nothing else in styles.xml changes."""

    def __init__(self, xml):
        self.xml = xml
        self.changed = False
        self.cache = {}
        m = re.search(r"<cellXfs\b[^>]*>(.*?)</cellXfs>", xml, re.S)
        if not m:
            raise TemplateError("The template's style table is missing.")
        self.xfs = re.findall(r"<xf\b[^>]*?/>|<xf\b[^>]*?>.*?</xf>", m.group(1), re.S)
        self.new_xfs = []
        self.fmt_ids = {}
        self.used_ids = set()
        for tag in re.findall(r"<numFmt\b[^>]*?/?>", xml):
            fid = re.search(r'\snumFmtId="(\d+)"', tag)
            code = re.search(r'\sformatCode="([^"]*)"', tag)
            if fid:
                self.used_ids.add(int(fid.group(1)))
            if fid and code:
                self.fmt_ids.setdefault(self._plain(code.group(1)), int(fid.group(1)))
        self.new_fmts = []

    @staticmethod
    def _plain(code):
        return code.replace("\\", "").replace("&quot;", "").replace('"', "").lower()

    def _fmt_id(self, fmt):
        code = DATE_FORMAT_CODES[fmt]
        key = self._plain(code)
        if key not in self.fmt_ids:
            new = max([163] + list(self.used_ids)) + 1
            self.used_ids.add(new)
            self.fmt_ids[key] = new
            self.new_fmts.append((new, code))
        return self.fmt_ids[key]

    @staticmethod
    def _set_attr(tag, name, value):
        if re.search(rf'\s{name}="[^"]*"', tag):
            return re.sub(rf'(\s{name}=")[^"]*(")', rf'\g<1>{value}\g<2>', tag, count=1)
        return tag.replace("<xf", f'<xf {name}="{value}"', 1)

    def date_style(self, old_style, fmt):
        key = (old_style, fmt)
        if key in self.cache:
            return self.cache[key]
        fid = self._fmt_id(fmt)
        idx = int(old_style) if old_style and int(old_style) < len(self.xfs) else 0
        base = self.xfs[idx]
        cur = re.search(r'\snumFmtId="(\d+)"', base)
        if cur and int(cur.group(1)) == fid and 'quotePrefix="1"' not in base:
            self.cache[key] = str(idx)
            return self.cache[key]
        tag = re.sub(r'\squotePrefix="[^"]*"', "", base)
        tag = self._set_attr(tag, "numFmtId", fid)
        tag = self._set_attr(tag, "applyNumberFormat", "1")
        self.new_xfs.append(tag)
        self.cache[key] = str(len(self.xfs) + len(self.new_xfs) - 1)
        self.changed = True
        return self.cache[key]

    def result(self):
        xml = self.xml
        if self.new_fmts:
            add = "".join(f'<numFmt numFmtId="{i}" formatCode="{c}"/>' for i, c in self.new_fmts)
            m = re.search(r"<numFmts\b[^>]*?(/?)>", xml)
            if m and m.group(1) == "/":            # empty list written as <numFmts count="0"/>
                xml = xml[:m.start()] + f'<numFmts count="{len(self.new_fmts)}">{add}</numFmts>' + xml[m.end():]
            elif m:
                end = xml.index("</numFmts>", m.end())
                xml = xml[:end] + add + xml[end:]
                cm = re.search(r'(<numFmts\b[^>]*\scount=")(\d+)(")', xml)
                if cm:
                    xml = xml[:cm.start(2)] + str(int(cm.group(2)) + len(self.new_fmts)) + xml[cm.end(2):]
            else:
                ss = re.search(r"<styleSheet\b[^>]*>", xml)
                xml = xml[:ss.end()] + f'<numFmts count="{len(self.new_fmts)}">{add}</numFmts>' + xml[ss.end():]
        if self.new_xfs:
            end = xml.index("</cellXfs>")
            xml = xml[:end] + "".join(self.new_xfs) + xml[end:]
            cm = re.search(r'(<cellXfs\b[^>]*\scount=")(\d+)(")', xml)
            if cm:
                xml = xml[:cm.start(2)] + str(len(self.xfs) + len(self.new_xfs)) + xml[cm.end(2):]
        return xml


_SST_REF_RE = re.compile(r'\st="s"[^>]*><v>(\d+)</v>')
_SI_RE = re.compile(r"<si\b[^>]*?(?:/>|>.*?</si>)", re.S)


def _sheet_rows(xml):
    """Yields (row_number, row_match) for every row in a sheet's cell data."""
    m = re.search(r"<sheetData\b[^>]*?(/>|>)", xml)
    if not m or m.group(1) == "/>":
        return
    end = xml.index("</sheetData>", m.end())
    last_r = 0
    for rm in _ROW_RE.finditer(xml, m.end(), end):
        ra = _ROW_R_ATTR.search(rm.group("attrs"))
        last_r = int(ra.group(1)) if ra else last_r + 1
        yield last_r, rm


_T_RE = re.compile(r"<t\b[^>]*?(?:/>|>(.*?)</t>)", re.S)
_RPH_RE = re.compile(r"<rPh\b.*?</rPh>", re.S)
_XESC_RE = re.compile(r"_x([0-9A-Fa-f]{4})_")


def _xml_text(raw):
    """The text Excel shows for the inside of a <t> element."""
    from xml.sax.saxutils import unescape
    text = unescape(raw, {"&quot;": '"', "&apos;": "'"})
    text = re.sub(r"&#x([0-9A-Fa-f]+);", lambda m: chr(int(m.group(1), 16)), text)
    text = re.sub(r"&#(\d+);", lambda m: chr(int(m.group(1))), text)
    return _XESC_RE.sub(lambda m: chr(int(m.group(1), 16)), text)


def _rich_text(xml_piece):
    return "".join(_xml_text(m.group(1) or "") for m in _T_RE.finditer(_RPH_RE.sub("", xml_piece)))


def xlsx_text_cells(sheet_xml, sst_xml):
    """{(row, col0): text} for the text cells of a sheet (shared and inline text; numbers,
    dates and formulas are left out)."""
    sst = [_rich_text(m.group(0)) for m in _SI_RE.finditer(sst_xml)] if sst_xml else []
    out = {}
    for m in _CELL_RE.finditer(sheet_xml):
        attrs, body = m.group("attrs"), m.group("body") or ""
        if "<f" in body:
            continue
        ref = _R_ATTR.search(attrs)
        if not ref or not ref.group(1):
            continue
        t = re.search(r'\st="([^"]+)"', attrs)
        kind = t.group(1) if t else ""
        if kind == "s":
            v = re.search(r"<v>(\d+)</v>", body)
            if not v or int(v.group(1)) >= len(sst):
                continue
            text = sst[int(v.group(1))]
        elif kind == "inlineStr":
            text = _rich_text(body)
        else:
            continue
        out[(int(ref.group(2)), column_index_from_string(ref.group(1)) - 1)] = text
    return out


def _target_shared_text_refs(xml, targets):
    """{(row, col0): shared-text index} for target cells whose value lives in the shared text list.
    Only cells in the target columns are looked at. Cells written without a reference
    (rare) aren't found here; they are then simply rewritten in the sheet, which is also correct."""
    cols = {get_column_letter(c + 1) for row in targets.values() for c in row}
    if not cols:
        return {}
    pat = re.compile(r'<c r="(' + "|".join(sorted(cols, key=len, reverse=True)) +
                     r')(\d+)"([^>]*?)(?:/>|>(.*?)</c>)', re.S)
    out = {}
    for m in pat.finditer(xml):
        rnum = int(m.group(2))
        row_targets = targets.get(rnum)
        if not row_targets:
            continue
        col0 = _col_letters_to_index0(m.group(1))
        if col0 in row_targets and re.search(r'\st="s"', m.group(3)):
            v = re.search(r"<v>(\d+)</v>", m.group(4) or "")
            if v:
                out[(rnum, col0)] = int(v.group(1))
    return out


def prepare_base(template_path, updates, replaces=None):
    """
    Builds everything shared by the batch.

    Each target cell is updated in the way that keeps the file closest to the template:
      - Excel stores most text in one shared list (sharedStrings.xml) and the cell just
        points at its entry. If an entry is used only by cells we're updating and they
        all get the same new value (each old TxnID, or the old date), the entry's text
        is swapped for the new value and the cells are left exactly as they are.
      - Any other target cell is rewritten in the sheet with the new text, keeping its
        style; shared-list entries left unused by that are emptied.
    TxnIDs become numbered placeholders, filled in per file.
    """
    entries, sheet_part, sheet_name = load_template_package(template_path)
    data_by_name = dict(entries)
    originals = dict(entries)

    targets = {}
    k = kp = 0  # TxnIDs are used column by column, top to bottom (same order as the original script)
    rk = {}     # rules with their own Start/End numbers: cells per file
    for ri, up in enumerate(updates):
        col0 = up["col_idx"]
        if up["logic"]["mode"] == MODE_PATTERN:
            pattern = up["logic"].get("pattern", "")
            has_n, has_p = pat.n_roles(pattern)
            own = rule_range(up) is not None
            for rnum in range(up["start"], up["end"] + 1):
                if own:
                    targets.setdefault(rnum, {})[col0] = pat.to_marked(pattern, rk.get(ri, 0), rnum, xml_escape, rule=ri)
                    rk[ri] = rk.get(ri, 0) + (has_n or has_p)
                    continue
                targets.setdefault(rnum, {})[col0] = pat.to_marked(pattern, k, rnum, xml_escape, kp)
                k += has_n
                kp += has_p
            continue
        if up["logic"]["mode"] == MODE_TXN:
            prefix = txn_prefix_of(up["logic"])
            prefix = xml_escape(prefix)
            for rnum in range(up["start"], up["end"] + 1):
                targets.setdefault(rnum, {})[col0] = f"{prefix}{_TOKEN_OPEN}{k}{_TOKEN_CLOSE}"
                k += 1
        elif up["logic"].get("as_text", True) is False:   # real Excel date
            wb_xml = next((d for n, d in entries if n == "xl/workbook.xml"), b"").decode("utf-8", "replace")
            date1904 = bool(re.search(r'<workbookPr\b[^>]*\sdate1904="(1|true)"', wb_xml))
            value = DateCell(excel_serial(up["logic"]["iso"], date1904), up["logic"]["fmt"])
            for rnum in range(up["start"], up["end"] + 1):
                targets.setdefault(rnum, {})[col0] = value
        else:                                              # text, exactly as shown
            value = xml_escape(str(up["logic"]["value"]))
            for rnum in range(up["start"], up["end"] + 1):
                targets.setdefault(rnum, {})[col0] = value

    sheet_xml = data_by_name[sheet_part].decode("utf-8")
    if _TOKEN_OPEN in sheet_xml:
        raise TemplateError("The template contains an unsupported special character.")
    sst_name = next((n for n, _ in entries if n.startswith("xl/") and n.endswith("sharedStrings.xml")), None)
    if replaces:                                   # find and replace: changed text cells become targets
        cells = xlsx_text_cells(sheet_xml, data_by_name[sst_name].decode("utf-8") if sst_name else "")
        cells = {k: v for k, v in cells.items() if k[1] not in targets.get(k[0], {})}
        for (rnum, col0), text in _replaced(cells, replaces).items():
            targets.setdefault(rnum, {})[col0] = xml_escape(text)

    # 1) Values that can be swapped inside the shared text list
    sst_new_text = {}
    total_refs = {}
    if sst_name:
        for n, d in entries:
            if n.startswith("xl/worksheets/") and n.endswith(".xml"):
                for idx in _SST_REF_RE.findall(d.decode("utf-8")):
                    total_refs[int(idx)] = total_refs.get(int(idx), 0) + 1
        groups = {}
        for rc, idx in _target_shared_text_refs(sheet_xml, targets).items():
            groups.setdefault(idx, []).append(rc)
        for idx, cells in groups.items():
            values = {targets[r][c] for r, c in cells}
            if any(not isinstance(v, str) for v in values):
                continue                                   # dates saved as numbers go in the sheet
            if total_refs.get(idx, 0) == len(cells) and len(values) == 1:
                sst_new_text[idx] = values.pop()
                for r, c in cells:
                    del targets[r][c]
                    if not targets[r]:
                        del targets[r]

    # 2) Everything else is written into the sheet
    replaced_sst = {}
    stats = {}
    styles_name = next((n for n, _ in entries if n.startswith("xl/") and n.endswith("styles.xml")), None)
    styles = _StyleEditor(data_by_name[styles_name].decode("utf-8")) if styles_name else None
    if targets:
        sheet_xml = patch_sheet_xml(sheet_xml, targets, replaced_sst, stats,
                                    styles.date_style if styles else None)
        sheet_bytes = sheet_xml.encode("utf-8")
    else:
        sheet_bytes = data_by_name[sheet_part]          # sheet untouched, byte for byte

    # 3) Update the shared text list
    sst_bytes = None
    if sst_name and (sst_new_text or replaced_sst):
        unused = {int(i) for i, c in replaced_sst.items() if total_refs.get(int(i), 0) == c}
        sst = data_by_name[sst_name].decode("utf-8")
        if _TOKEN_OPEN in sst:
            raise TemplateError("The template contains an unsupported special character.")
        counter = [-1]

        def swap(m):
            counter[0] += 1
            i = counter[0]
            if i in sst_new_text:
                return f"<si><t>{sst_new_text[i]}</t></si>"
            if i in unused:
                return "<si><t/></si>"
            return m.group(0)

        sst = _SI_RE.sub(swap, sst)
        removed_refs = sum(replaced_sst.values())
        cm = re.search(r'(<sst\b[^>]*\scount=")(\d+)(")', sst)
        if cm and removed_refs:
            sst = sst[:cm.start(2)] + str(max(0, int(cm.group(2)) - removed_refs)) + sst[cm.end(2):]
        sst_bytes = sst.encode("utf-8")

    # Excel's formula calculation list must go only if a formula cell was overwritten
    # (Excel rebuilds it silently); otherwise it is kept exactly as in the template.
    if stats.get("formula_replaced"):
        entries = _drop_calc_chain(entries)
    entries = _recalc_on_open(entries)

    # 4) Split parts that hold TxnID placeholders into chunks for fast per-file filling
    parts, templated, placed, p_placed, r_placed = [], {}, set(), set(), set()
    for name, data in entries:
        if name == sheet_part:
            data = sheet_bytes
        elif name == sst_name and sst_bytes is not None:
            data = sst_bytes
        elif name == styles_name and styles is not None and styles.changed:
            data = styles.result().encode("utf-8")
        if name in (sheet_part, sst_name):
            text = data.decode("utf-8")
            if _TOKEN_OPEN in text:
                pieces = _TOKEN_RE.split(text)
                templated[name] = (pieces[0::2], pieces[1::2])
                placed |= pat.n_offsets(text)
                p_placed |= pat.p_offsets(text)
                r_placed |= pat.r_offsets(text)
                data = None
        parts.append((name, data))
    if len(placed) != k or len(p_placed) != kp or len(r_placed) != sum(rk.values()):
        raise TemplateError("Couldn't place every TxnID in the file.")
    return {"parts": parts, "templated": templated, "txn_count": k, "p_count": kp, "rule_counts": rk,
            "sheet_name": sheet_name,
            "originals": originals,
            "swapped_in_list": len(sst_new_text), "rewritten_cells": sum(len(v) for v in targets.values())}


# =====================================================================
# MINIMAL ZIP WRITER (reuses pre-compressed parts for every file)
# =====================================================================
def _dos_datetime(ts=None):
    t = time.localtime(ts or time.time())
    dtime = (t.tm_hour << 11) | (t.tm_min << 5) | (t.tm_sec // 2)
    ddate = ((max(t.tm_year, 1980) - 1980) << 9) | (t.tm_mon << 5) | t.tm_mday
    return dtime, ddate


def _precompress(name, data, level=6):
    """Packs one part. level 0 = stored without compression (as some templates do)."""
    crc = zlib.crc32(data) & 0xFFFFFFFF
    if level == 0:
        return (name.encode("utf-8"), crc, len(data), len(data), data, 0)
    if isinstance(level, tuple):
        comp = _deflate_mixed(data, *level)
    else:
        c = zlib.compressobj(level, zlib.DEFLATED, -15)
        comp = c.compress(data) + c.flush()
    return (name.encode("utf-8"), crc, len(comp), len(data), comp, 8)


def _deflate_pieces(data, chunk, level):
    """Packs data in independent pieces of `chunk` bytes (each ends on a sync flush, the last
    finishes the stream). The pieces join into one valid deflate stream, and their sizes add up."""
    out = []
    n = max(1, -(-len(data) // chunk))
    for i in range(n):
        c = zlib.compressobj(level, zlib.DEFLATED, -15)
        piece = c.compress(data[i * chunk:(i + 1) * chunk])
        piece += c.flush(zlib.Z_FINISH if i == n - 1 else zlib.Z_SYNC_FLUSH)
        out.append(piece)
    return out


def _deflate_mixed(data, a, b, k, chunk):
    """The first k pieces packed at level b, the rest at level a: a size between the two."""
    n = max(1, -(-len(data) // chunk))
    out = []
    for i in range(n):
        c = zlib.compressobj(b if i < k else a, zlib.DEFLATED, -15)
        piece = c.compress(data[i * chunk:(i + 1) * chunk])
        piece += c.flush(zlib.Z_FINISH if i == n - 1 else zlib.Z_SYNC_FLUSH)
        out.append(piece)
    return b"".join(out)


def _read_raw_parts(path):
    """The template's parts exactly as packed: {name: (name_bytes, crc, csize, usize, raw, method)}.
    Unchanged parts are copied into every file as-is, so they keep the template's exact size."""
    out = {}
    with zipfile.ZipFile(path) as zf, open(path, "rb") as f:
        for info in zf.infolist():
            if info.is_dir() or info.compress_type not in (0, 8) or info.flag_bits & 0x1:
                continue
            f.seek(info.header_offset)
            h = f.read(30)
            if len(h) < 30 or struct.unpack("<I", h[:4])[0] != 0x04034B50:
                continue
            n_len, x_len = struct.unpack("<HH", h[26:30])
            f.seek(info.header_offset + 30 + n_len + x_len)
            raw = f.read(info.compress_size)
            out[info.filename] = (info.filename.encode("utf-8"), info.CRC & 0xFFFFFFFF,
                                  info.compress_size, info.file_size, raw, info.compress_type)
    return out


def _matching_level(new_data, raw_entry):
    """The compression strength (1-9) at which this part's NEW content packs closest to
    the size the template's version of the part had (zlib's levels are coarse and not in
    order, so they are all tried). 0 = the template stored the part unpacked.
    Large parts: the 3 most promising levels are picked on a slice, then checked on the
    whole content. Runs once per batch, not per file."""
    if raw_entry is None:
        return 6
    method, csize, usize = raw_entry[5], raw_entry[2], raw_entry[3]
    if method == 0 or not usize:
        return 0

    def packed(data, level):
        c = zlib.compressobj(level, zlib.DEFLATED, -15)
        return len(c.compress(data) + c.flush())

    if len(new_data) <= 8_000_000:
        candidates = range(1, 10)
    else:
        sample = new_data[:4_000_000]
        aim = csize / usize * len(sample)
        candidates = sorted(range(1, 10), key=lambda lv: abs(packed(sample, lv) - aim))[:3]
    return min(candidates, key=lambda lv: abs(packed(new_data, lv) - csize))


def _pad_fields(pad, count):
    """Splits `pad` bytes into standard zip 'padding' extra fields (ID 0xD935, as used by
    Android's zipalign), at most PAD_PER_ENTRY bytes each, one per part. Readers skip them."""
    if pad <= 0:
        return [b""] * count
    n = -(-pad // PAD_PER_ENTRY)
    if n > count or pad < 4:
        raise ValueError("internal: padding does not fit")
    sizes = [pad // n + (1 if i < pad % n else 0) for i in range(n)]
    fields = [struct.pack("<HH", 0xD935, sz - 4) + b"\0" * (sz - 4) for sz in sizes]
    return fields + [b""] * (count - n)


def _write_zip(path, parts, dtime, ddate, pad=0):
    """parts: list of (name_bytes, crc, csize, usize, packed_bytes, method).
    pad: bytes of padding (zip extra fields in the part headers) that make the file exactly
    the template's size. Excel and other spreadsheet programs skip them."""
    central = []
    offset = 0
    extras = _pad_fields(pad, len(parts))
    with open(path, "wb") as f:
        for (name, crc, csize, usize, comp, method), extra in zip(parts, extras):
            flags = 0x800 if any(b > 127 for b in name) else 0
            header = struct.pack("<IHHHHHIIIHH", 0x04034B50, 20, flags, method, dtime, ddate,
                                 crc, csize, usize, len(name), len(extra))
            f.write(header)
            f.write(name)
            f.write(extra)
            f.write(comp)
            central.append(struct.pack("<IHHHHHHIIIHHHHHII", 0x02014B50, 20, 20, flags, method,
                                       dtime, ddate, crc, csize, usize, len(name),
                                       0, 0, 0, 0, 0, offset) + name)
            offset += len(header) + len(name) + len(extra) + csize
            if offset >= 0xFFFFFFFF:
                raise ValueError("Generated file would be larger than 4 GB.")
        cd = b"".join(central)
        f.write(cd)
        f.write(struct.pack("<IHHHHIIH", 0x06054B50, 0, 0, len(parts), len(parts),
                            len(cd), offset, 0))


# ---------------------------------------------------------------- matching the template's size
ZIP_ENTRY_OVERHEAD = 76     # per part: local header (30) + central directory entry (46), plus the name twice
ZIP_END = 22                # end-of-archive record (no comment)
PAD_PER_ENTRY = 16000       # padding per part header; LibreOffice rejects fields over ~32 KB


def _pad_ok(gap, cap):
    return gap == 0 or 4 <= gap <= cap


def _entry_size(part):
    return ZIP_ENTRY_OVERHEAD + 2 * len(part[0]) + part[2]


def _zip_total(parts):
    """Exact size of the file _write_zip writes for these parts, before any comment."""
    return sum(_entry_size(p) for p in parts) + ZIP_END


def _pad_for(parts, target):
    """Padding that makes the file exactly `target` bytes, or 0 if that isn't possible."""
    pad = target - _zip_total(parts)
    return pad if _pad_ok(pad, PAD_PER_ENTRY * len(parts)) else 0


def _plan(fixed_bytes, choices, target, margin, cap):
    """Picks one option per changed part so the file can be padded to exactly `target` bytes.
    choices: list (one per part with a choice) of lists of (key, entry_bytes).
    Prefers the smallest padding; if no combination fits, the one closest to the target.
    Returns (keys, fits)."""
    best = None
    for combo in itertools.product(*choices):
        total = fixed_bytes + sum(c[1] for c in combo) + ZIP_END
        gap = target - total
        if (gap == 0 or max(margin, 4) <= gap) and gap <= cap - margin:
            rank = (0, gap)
        elif gap > cap - margin:
            rank = (1, gap)
        else:
            rank = (2, -gap)
        if best is None or rank < best[0]:
            best = (rank, [c[0] for c in combo])
    return best[1], best[0][0] == 0


def _level_options(name, data, raw_entry=None, include_raw=False):
    """Every way to pack one part: levels 1-9 (and the template's own packing, if allowed)."""
    opts = {lv: _precompress(name, data, lv) for lv in range(1, 10)}
    if include_raw and raw_entry is not None:
        opts["raw"] = raw_entry
    return opts


def _fit_mixed(name, data, parts_with_hole, hole, target, margin, cap):
    """Finds a mixed packing (a, b, k, chunk) for one part so the whole file can be padded to
    exactly `target` bytes. parts_with_hole: all parts, with None in place of this one."""
    others = sum(_entry_size(p) for p in parts_with_hole if p is not None) + ZIP_END
    fixed = ZIP_ENTRY_OVERHEAD + 2 * len(name.encode("utf-8"))
    hi = target - others - fixed - max(margin, 4)      # largest packed size that still fits
    lo = target - others - fixed - (cap - margin)      # smallest
    if hi < 0 or lo > hi:
        return None
    chunk = min(1 << 20, max(1 << 16, len(data) // 128))
    sizes = {lv: [len(p) for p in _deflate_pieces(data, chunk, lv)] for lv in (1, 6, 9)}
    best = None
    for a, b in ((1, 6), (6, 9), (1, 9)):
        sa, sb = sizes[a], sizes[b]
        total = sum(sa)
        for k in range(len(sa) + 1):
            if k:
                total += sb[k - 1] - sa[k - 1]
            if lo <= total <= hi:
                gap = hi - total
                if best is None or gap < best[0]:
                    best = (gap, (a, b, k, chunk))
    return best[1] if best else None


def fit_parts(entries, raw, originals, target, margin, cache=None):
    """
    entries: list of (name, data) where data is the part's final content, or None when the part
    is unchanged from the original file. Returns (parts, pad, exact).
    Unchanged parts are copied exactly as packed. Changed parts are packed at the strengths
    that let the whole file be topped up to exactly `target` bytes; if the content grew too much
    for that, the largest unchanged part is repacked more tightly to make room.
    cache (dict) remembers the choice so similar files are done with a single packing each.
    """
    changed = [(n, d) for n, d in entries if d is not None]
    fixed = [raw[n] for n, d in entries if d is None]
    cap = PAD_PER_ENTRY * len(entries)

    def assemble(packed):
        return [packed[n] if n in packed else raw[n] for n, _ in entries]

    # 1) the choice that fitted the previous similar file
    if (cache and cache.get("levels") is not None
            and set(cache["levels"]) == {n for n, _ in changed}
            and all(n in raw and n in originals for n in cache.get("repack", {}))):
        packed = {}
        for n, d in changed:
            packed[n] = _precompress(n, d, cache["levels"][n])
        for n, lv in cache.get("repack", {}).items():
            packed[n] = raw[n] if lv == "raw" else _precompress(n, originals[n], lv)
        parts = assemble(packed)
        pad = target - _zip_total(parts)
        if _pad_ok(pad, cap):
            return parts, pad, True

    # 2) search the changed parts' packing strengths
    opts = {n: _level_options(n, d) for n, d in changed}
    fixed_bytes = sum(_entry_size(p) for p in fixed)
    keys, fits = _plan(fixed_bytes, [[(k, _entry_size(v)) for k, v in opts[n].items()] for n, _ in changed],
                       target, margin, cap)
    repack = {}
    if not fits:
        # 3) make room by repacking the largest unchanged part (the sheet, usually) as well
        big = max((n for n, d in entries if d is None and n in originals), key=lambda n: raw[n][2], default=None)
        if big is not None:
            opts[big] = _level_options(big, originals[big], raw[big], include_raw=True)
            fixed_bytes -= _entry_size(raw[big])
            names = [n for n, _ in changed] + [big]
            keys2, fits2 = _plan(fixed_bytes, [[(k, _entry_size(v)) for k, v in opts[n].items()] for n in names],
                                 target, margin, cap)
            if fits2:
                keys, fits = keys2[:-1], True
                repack = {big: keys2[-1]}
    packed = {n: opts[n][k] for (n, _), k in zip(changed, keys)}
    for n, k in repack.items():
        packed[n] = opts[n][k]
    if not fits:
        # 4) finer control: pack the largest part in pieces, some at one strength and the rest
        #    at another, so its size can land almost anywhere between the two
        content = dict(changed)
        big = max((n for n, _ in entries if n in content or n in originals),
                  key=lambda n: len(content.get(n, originals.get(n, b""))), default=None)
        if big is not None:
            data = content[big] if big in content else originals[big]
            mixed = _fit_mixed(big, data, assemble({**packed, big: None}), big, target, margin, cap)
            if mixed is not None:
                packed[big] = _precompress(big, data, mixed)
                if big in content:
                    keys = [mixed if n == big else k for (n, _), k in zip(changed, keys)]
                else:
                    repack = {big: mixed}
                fits = True
    if cache is not None:
        cache["levels"] = {n: k for (n, _), k in zip(changed, keys)}
        cache["repack"] = repack
    parts = assemble(packed)
    pad = _pad_for(parts, target)
    return parts, pad, pad > 0 or _zip_total(parts) == target


# =====================================================================
# .XLS FILES (Excel 97-2003): same rules, done by xls_support.py
# =====================================================================
def _replaced(cells, replaces):
    try:
        return rsup.cell_changes(cells, replaces)
    except rsup.ReplaceError as e:
        raise TemplateError(str(e))


def xls_plan(file_bytes, updates, replaces=None):
    """Plans the changes for one .xls file (TxnIDs, text dates, real Excel dates)."""
    targets, k, kp, rk = {}, 0, 0, {}
    for ri, up in enumerate(updates):
        col0 = up["col_idx"]
        own = rule_range(up) is not None
        if col0 >= xls.XLS_MAX_COLS:
            raise TemplateError(f"Column {up['col']} is beyond the last column of an .xls file (IV).")
        if up["end"] > xls.XLS_MAX_ROWS:
            raise TemplateError(f"Column {up['col']}: .xls files have at most {xls.XLS_MAX_ROWS:,} rows "
                                f"(end row {up['end']:,}). Use .xlsx for more rows.")
        logic = up["logic"]
        for rnum in range(up["start"], up["end"] + 1):
            if logic["mode"] == MODE_PATTERN and own:
                has_n, has_p = pat.n_roles(logic.get("pattern", ""))
                targets[(rnum - 1, col0)] = ("dyn", pat.to_marked(logic.get("pattern", ""), rk.get(ri, 0), rnum, rule=ri), k)
                rk[ri] = rk.get(ri, 0) + (has_n or has_p)
            elif logic["mode"] == MODE_PATTERN:
                has_n, has_p = pat.n_roles(logic.get("pattern", ""))
                targets[(rnum - 1, col0)] = ("dyn", pat.to_marked(logic.get("pattern", ""), k, rnum, kp=kp), k)
                k += has_n
                kp += has_p
            elif logic["mode"] == MODE_TXN:
                targets[(rnum - 1, col0)] = ("txn", txn_prefix_of(logic), k)
                k += 1
            elif logic.get("as_text", True) is False:
                targets[(rnum - 1, col0)] = ("date", logic["iso"], logic["fmt"])
            else:
                targets[(rnum - 1, col0)] = ("text", str(logic["value"]))
    if replaces:                                   # find and replace: changed text cells
        cells = {k: v for k, v in _xls_call(xls.text_cells, file_bytes).items() if (k[0] - 1, k[1]) not in targets}
        for (rnum, col0), text in _replaced(cells, replaces).items():
            targets[(rnum - 1, col0)] = ("text", text)
    plan = _xls_call(xls.plan_changes, file_bytes, targets, None, DATE_FORMAT_CODES.get, None)
    if plan.txn_count != k or plan.p_count != kp or plan.r_count != sum(rk.values()):
        raise TemplateError("Couldn't place every TxnID in the file.")
    plan.rule_counts = rk
    return plan


_XLS_WRITER = {}   # per worker process: the container writer for the current template


def _xls_writer(plan):
    w = _XLS_WRITER.get(id(plan))
    if w is None:
        _XLS_WRITER.clear()
        cf = xls.CompoundFile(plan.file_bytes)
        w = _XLS_WRITER[id(plan)] = xls.StreamWriter(cf, plan.wbi)
    return w


# =====================================================================
# WORKER
# =====================================================================
def _free_memory():
    """Bytes of memory free for new work, or None if it can't be read."""
    try:
        if os.name == "nt":
            import ctypes

            class _MS(ctypes.Structure):
                _fields_ = [("dwLength", ctypes.c_ulong), ("dwMemoryLoad", ctypes.c_ulong),
                            ("ullTotalPhys", ctypes.c_ulonglong), ("ullAvailPhys", ctypes.c_ulonglong),
                            ("ullTotalPageFile", ctypes.c_ulonglong), ("ullAvailPageFile", ctypes.c_ulonglong),
                            ("ullTotalVirtual", ctypes.c_ulonglong), ("ullAvailVirtual", ctypes.c_ulonglong),
                            ("ullAvailExtendedVirtual", ctypes.c_ulonglong)]
            ms = _MS()
            ms.dwLength = ctypes.sizeof(_MS)
            if ctypes.windll.kernel32.GlobalMemoryStatusEx(ctypes.byref(ms)):
                return int(ms.ullAvailPhys)
            return None
        with open("/proc/meminfo") as f:
            for line in f:
                if line.startswith("MemAvailable:"):
                    return int(line.split()[1]) * 1024
    except Exception:
        pass
    return None


POOL_MIN_SECONDS = 60     # extra cores only pay off when the rest of a batch takes at least this long


def _run_tasks(work, tasks, shared, parallel, file_size, on_result):
    """Builds every task, one by one or on several cores. Starting helper processes takes
    seconds (much longer on PCs whose security software checks each new process), so the
    first file is always built here and timed; more cores are used only when the rest of
    the batch would take POOL_MIN_SECONDS or more on one core. Returns the cores used."""
    if not tasks:
        return 1
    _init_worker(shared)
    t0 = time.time()
    on_result(work(tasks[0]))
    rest = tasks[1:]
    cores = 1
    if parallel and len(rest) > 3 and (time.time() - t0) * len(rest) >= POOL_MIN_SECONDS:
        try:
            cores = _worker_count(len(rest), file_size)
            if cores > 1:
                with Pool(processes=cores, initializer=_init_worker, initargs=(shared,)) as pool:
                    for res in pool.imap_unordered(work, rest, chunksize=1):
                        on_result(res)
        except Exception:
            cores = 1  # finish whatever is left one by one
    return cores


def _worker_count(n_files, file_size):
    """How many files to build at once: one per CPU core, but no more than free memory allows.
    Building one file takes roughly 20x its packed size in memory (0.6 GB for a 30 MB file)."""
    cores = max(1, min(cpu_count(), n_files))
    free = _free_memory()
    if free:
        per_worker = 20 * file_size + (64 << 20)
        cores = max(1, min(cores, int(free * 0.7) // per_worker))
    return cores


# Data shared by every file in a batch is sent to each worker process once.
_SHARED = {}


def _init_worker(shared):
    global _SHARED
    _SHARED = shared


def generate_single_file(task):
    fn_num, txn_start_val, rel_name, file_no, index = task
    s = _SHARED
    full_path = os.path.join(s["target_dir"], rel_name)
    os.makedirs(os.path.dirname(full_path), exist_ok=True)
    if s.get("xls_plan") is not None:
        plan = s["xls_plan"]
        data = xls.write_file(plan, txn_start_val, _xls_writer(plan), file_no, index)
        with open(full_path, "wb") as f:
            f.write(data)
        return fn_num, pat.n_part(txn_start_val) - s["txn_count"], full_path, len(data) == s["target_size"]

    zip_parts = []
    for item in s["parts"]:
        if isinstance(item, str):                      # a part holding TxnID placeholders
            chunks, slots = s["templated"][item]
            tokens = s.setdefault("_tokens", {}).get(item)
            if tokens is None:                         # read the markers once per part
                tokens = s["_tokens"][item] = pat.read_tokens(slots)
            pieces = [None] * (len(chunks) + len(slots))
            pieces[0::2] = chunks
            pieces[1::2] = pat.fill_many(tokens, txn_start_val, file_no, index)
            zip_parts.append(_precompress(item, "".join(pieces).encode("utf-8"), s["levels"][item]))
        else:
            zip_parts.append(item)
    pad = _pad_for(zip_parts, s["target_size"])
    _write_zip(full_path, zip_parts, s["dtime"], s["ddate"], pad)
    return fn_num, pat.n_part(txn_start_val) - s["txn_count"], full_path, (_zip_total(zip_parts) + pad == s["target_size"])


# =====================================================================
# BATCH RUNNER
# =====================================================================
def run_batch(template_path, n_files, naming_prefix, updates, output_dir,
              tracker_dir, parallel=True, progress_cb=None, stage_cb=None):
    """
    Runs the full pipeline.
    progress_cb(done, total) is called as files finish; stage_cb(text) on each step.
    Returns a summary dict.
    """
    stage = stage_cb or (lambda _t: None)
    overall_start = time.time()
    extension = os.path.splitext(template_path)[1]
    if is_text_path(template_path):
        os.makedirs(output_dir, exist_ok=True)
        return _run_batch_txt(template_path, n_files, naming_prefix, updates, output_dir, tracker_dir,
                              progress_cb, stage, overall_start, extension)
    updates = [
        {**u, "col": str(u["col"]).strip().upper(),
         "col_idx": column_index_from_string(str(u["col"]).strip().upper()) - 1,
         "start": int(u["start"]), "end": int(u["end"])}
        for u in updates
    ]
    os.makedirs(output_dir, exist_ok=True)

    if is_xls_path(template_path):
        return _run_batch_xls(template_path, n_files, naming_prefix, updates, output_dir, tracker_dir,
                              parallel, progress_cb, stage, overall_start, extension)

    # Step 1: read the template and prepare the shared copy
    stage("Preparing template...")
    t1 = time.time()
    base = prepare_base(template_path, updates)
    # Unchanged parts: copied exactly as packed in the template (same bytes, same size).
    # Changed parts: packed about as tightly as the template packed them.
    raw = _read_raw_parts(template_path)
    originals = base.pop("originals")
    try:                                    # realistic TxnIDs for judging how the new content packs
        sample_trk = Tracker(tracker_dir)
        sample_start = sample_trk.peek()[1]
        if base["p_count"]:
            sample_start = pat.start_at(sample_start, sample_trk.peek_prefix()[1])
    except TrackerError:
        sample_start = pat.start_at(DEFAULT_COUNTER_SEED, DEFAULT_COUNTER_SEED if base["p_count"] else None)
    if base["rule_counts"]:
        sample_start = pat.Starts(pat.n_part(sample_start),
                                  sample_start[1] if isinstance(sample_start, tuple) else None,
                                  range_starts(updates, {}))
    # Choose packing so every file can be made exactly the template's size: parts with TxnIDs
    # are judged on a realistic sample (their size varies a little per file, hence the margin).
    target = os.path.getsize(template_path)
    entries, samples = [], {}
    for name, data in base["parts"]:
        if data is None:
            chunks, slots = base["templated"][name]
            pieces = [None] * (len(chunks) + len(slots))
            pieces[0::2] = chunks
            pieces[1::2] = [pat.fill(t, sample_start, 99999999, 1) for t in slots]
            samples[name] = "".join(pieces).encode("utf-8")
            entries.append((name, samples[name]))
        elif name in raw and data == originals.get(name):
            entries.append((name, None))
        else:
            entries.append((name, data))
    cache = {}
    sample_parts, _pad, _ok = fit_parts(entries, raw, originals, target, margin=4096, cache=cache)
    chosen = {p[0].decode("utf-8"): p for p in sample_parts}
    parts, levels = [], {}
    for name, data in base["parts"]:
        if data is None:
            levels[name] = cache["levels"][name]
            parts.append(name)
        else:
            parts.append(chosen[name])
    step1 = time.time() - t1

    # Step 2: reserve numbers (counters move past the whole batch before generating)
    stage("Reserving numbers from tracker...")
    t2 = time.time()
    per_file, p_per = base["txn_count"], base["p_count"]
    rule_counts = base["rule_counts"]
    check_ranges(updates, rule_counts, n_files)
    tracker = Tracker(tracker_dir)
    fn_numbers, txn_base, names, file_nos, p_base = _reserve_names(tracker, naming_prefix, n_files, per_file, output_dir,
                                                                   extension, p_per_file=p_per)
    step2 = time.time() - t2

    # Step 3: generation, each file gets its own TxnID block so IDs never repeat
    stage("Generating files...")
    t3 = time.time()
    dtime, ddate = _dos_datetime()
    shared = {
        "parts": parts, "templated": base["templated"], "txn_count": per_file, "levels": levels,
        "target_size": target,
        "naming_prefix": naming_prefix, "extension": extension, "target_dir": output_dir,
        "dtime": dtime, "ddate": ddate,
    }
    tasks = [(fn_numbers[i], _start(txn_base, per_file, p_base, p_per, i, updates, rule_counts), names[i], file_nos[i], i + 1)
             for i in range(n_files)]

    results = []

    def got(res):
        results.append(res)
        if progress_cb:
            progress_cb(len(results), n_files)
    cores = _run_tasks(generate_single_file, tasks, shared, parallel, os.path.getsize(template_path), got)
    if len(results) < n_files:
        _init_worker(shared)
        done = {r[0] for r in results}
        for task in tasks:
            if task[0] in done:
                continue
            results.append(generate_single_file(task))
            if progress_cb:
                progress_cb(len(results), n_files)
    step3 = time.time() - t3

    results.sort(key=lambda r: -r[0])
    return {
        "files": [r[2] for r in results],
        "template_size": target,
        "exact_size": sum(1 for r in results if r[3]),
        "output_dir": output_dir,
        "sheet_name": base["sheet_name"],
        "step1": step1,
        "step2": step2,
        "step3": step3,
        "total": time.time() - overall_start,
        "cores": cores,
        "txn_range": [txn_base, txn_base - n_files * per_file + 1] if per_file else None,
        "prefix_range": [p_base, p_base - n_files * p_per + 1] if p_per else None,
        "fn_range": _fn_range(naming_prefix, fn_numbers),
        "rule_ranges": ranges_used(updates, {r: c * n_files for r, c in rule_counts.items()}, rule_counts, n_files),
        "first_file": _shown_name(results[0][2], output_dir) if results else None,
        "last_file": _shown_name(results[-1][2], output_dir) if results else None,
    }


def _start(txn_base, per_file, p_base, p_per, i, updates=None, rule_counts=None):
    n = txn_base - i * per_file
    p = p_base - i * p_per if p_per else None
    if rule_counts:
        return pat.Starts(n, p, range_starts(updates, {r: c * i for r, c in rule_counts.items()}))
    return pat.start_at(n, p)


def _shown_name(path, output_dir):
    return os.path.relpath(path, output_dir)


def _fn_range(naming, fn_numbers):
    spec = naming_spec(naming)
    if spec["mode"] == "same":
        return None
    if spec["range"]:
        own = range_file_numbers(naming, len(fn_numbers))
        return [own[0], own[-1]]
    return [fn_numbers[0], fn_numbers[-1]]


def _reserve_names(tracker, naming, n_files, per_file, output_dir, extension, txn_total=None, p_per_file=0):
    """Checks no file would be overwritten, then reserves the numbers. Returns
    (sort keys, first TxnID, relative file names, file numbers, first prefix number).
    Same-name files take no file numbers."""
    spec = naming_spec(naming)
    same = spec["mode"] == "same"
    prefix_fn = prefix_file_numbers(naming)
    exts = [extension] * n_files
    own = range_file_numbers(naming, n_files)
    if own is not None:
        names = planned_names(naming, n_files, exts, own)
        taken = [nm for nm in names if os.path.exists(os.path.join(output_dir, nm))]
        if taken:
            raise TemplateError(f"{len(taken)} file(s) already exist in the output folder, e.g. {taken[0]}. "
                                f"Choose another folder, file name or Start number so nothing is overwritten.")
        if len({os.path.normcase(x) for x in names}) != n_files:
            raise TemplateError("Two files would get the same name. Put the number in the file name.")
        _fn, txn_base = tracker.reserve(n_files, per_file, file_numbers=False, txn_total=txn_total,
                                        p_total=n_files * p_per_file)
        return [n_files - i for i in range(n_files)], txn_base, names, own, tracker.p_start
    if same:
        names = planned_names(naming, n_files, exts)
    else:
        fn_peek = file_numbers_next(tracker, naming)
        names = planned_names(naming, n_files, exts, [fn_peek - i for i in range(n_files)])
    taken = [nm for nm in names if os.path.exists(os.path.join(output_dir, nm))]
    if taken:
        raise TemplateError(f"{len(taken)} file(s) already exist in the output folder, e.g. {taken[0]}. "
                            f"Choose another folder or file name so nothing is overwritten.")
    if len({os.path.normcase(x) for x in names}) != n_files:
        raise TemplateError("Two files would get the same name. Add {file} or {i} to the file name.")
    fn_numbers, txn_base = tracker.reserve(n_files, per_file, file_numbers=not same, txn_total=txn_total,
                                           p_total=n_files * p_per_file, prefix_file_numbers=prefix_fn)
    p_base = tracker.p_start
    if same:
        return [n_files - i for i in range(n_files)], txn_base, names, [i + 1 for i in range(n_files)], p_base
    names = planned_names(naming, n_files, exts, fn_numbers)
    taken = [nm for nm in names if os.path.exists(os.path.join(output_dir, nm))]
    if taken:
        raise TemplateError(f"{len(taken)} file(s) already exist, e.g. {taken[0]}.")
    return fn_numbers, txn_base, names, list(fn_numbers), p_base


def _run_batch_xls(template_path, n_files, naming_prefix, updates, output_dir, tracker_dir,
                   parallel, progress_cb, stage, overall_start, extension):
    stage("Preparing template...")
    t1 = time.time()
    with open(template_path, "rb") as f:
        file_bytes = f.read()
    plan = xls_plan(file_bytes, updates)
    target = len(file_bytes)
    step1 = time.time() - t1

    stage("Reserving numbers from tracker...")
    t2 = time.time()
    per_file, p_per = plan.txn_count, plan.p_count
    rule_counts = plan.rule_counts
    check_ranges(updates, rule_counts, n_files)
    fn_numbers, txn_base, names, file_nos, p_base = _reserve_names(Tracker(tracker_dir), naming_prefix, n_files, per_file,
                                                                   output_dir, extension, p_per_file=p_per)
    step2 = time.time() - t2

    stage("Generating files...")
    t3 = time.time()
    shared = {"xls_plan": plan, "txn_count": per_file, "target_size": target,
              "naming_prefix": naming_prefix, "extension": extension, "target_dir": output_dir}
    tasks = [(fn_numbers[i], _start(txn_base, per_file, p_base, p_per, i, updates, rule_counts), names[i], file_nos[i], i + 1)
             for i in range(n_files)]
    results = []

    def got(res):
        results.append(res)
        if progress_cb:
            progress_cb(len(results), n_files)
    cores = _run_tasks(generate_single_file, tasks, shared, parallel, target, got)
    if len(results) < n_files:
        _init_worker(shared)
        done = {r[0] for r in results}
        for task in tasks:
            if task[0] in done:
                continue
            results.append(generate_single_file(task))
            if progress_cb:
                progress_cb(len(results), n_files)
    step3 = time.time() - t3
    results.sort(key=lambda r: -r[0])
    return {
        "files": [r[2] for r in results], "template_size": target,
        "exact_size": sum(1 for r in results if r[3]), "output_dir": output_dir,
        "sheet_name": plan.sheet_name, "step1": step1, "step2": step2, "step3": step3,
        "total": time.time() - overall_start, "cores": cores,
        "txn_range": [txn_base, txn_base - n_files * per_file + 1] if per_file else None,
        "prefix_range": [p_base, p_base - n_files * p_per + 1] if p_per else None,
        "fn_range": _fn_range(naming_prefix, fn_numbers),
        "rule_ranges": ranges_used(updates, {r: c * n_files for r, c in rule_counts.items()}, rule_counts, n_files),
        "first_file": _shown_name(results[0][2], output_dir) if results else None,
        "last_file": _shown_name(results[-1][2], output_dir) if results else None,
    }


def _run_batch_txt(template_path, n_files, naming_prefix, updates, output_dir, tracker_dir,
                   progress_cb, stage, overall_start, extension):
    stage("Preparing template...")
    t1 = time.time()
    rules = txt_rules(updates)
    mod = text_module(template_path)
    tracker = Tracker(tracker_dir, kind=tracker_kind(template_path))
    errors = mod.validate_rules(rules, tracker.peek()[1])
    if errors:
        raise TemplateError(" ".join(errors))
    try:
        plan = mod.Plan(mod.read_text(template_path), rules)
    except (txt.TxtError, csvf.CsvError) as e:
        raise TemplateError(str(e))
    step1 = time.time() - t1

    rule_counts = plan.rule_counts
    check_ranges(rules, rule_counts, n_files)
    stage("Reserving numbers from tracker...")
    t2 = time.time()
    fn_numbers, txn_base, names, file_nos, p_base = _reserve_names(tracker, naming_prefix, n_files, plan.count, output_dir,
                                                                   extension, p_per_file=plan.p_count)
    step2 = time.time() - t2

    stage("Generating files...")
    t3 = time.time()
    files, exact = [], 0
    for i in range(n_files):
        out = plan.build(_start(txn_base, plan.count, p_base, plan.p_count, i, rules, rule_counts), file_nos[i], i + 1)
        path = os.path.join(output_dir, names[i])
        os.makedirs(os.path.dirname(path), exist_ok=True)
        with open(path, "wb") as f:
            f.write(out)
        files.append(path)
        exact += len(out) == plan.size
        if progress_cb:
            progress_cb(i + 1, n_files)
    step3 = time.time() - t3
    first_id = plan.first_id(_start(txn_base, plan.count, p_base, plan.p_count, 0, rules, rule_counts))
    return {
        "files": files, "template_size": plan.size, "exact_size": exact, "output_dir": output_dir,
        "sheet_name": None, "records": plan.count, "first_id": first_id, "skipped_lines": plan.skipped,
        "step1": step1, "step2": step2, "step3": step3, "total": time.time() - overall_start, "cores": 1,
        "txn_range": [txn_base, txn_base - n_files * plan.count + 1] if plan.count else None,
        "prefix_range": [p_base, p_base - n_files * plan.p_count + 1] if plan.p_count else None,
        "fn_range": _fn_range(naming_prefix, fn_numbers),
        "rule_ranges": ranges_used(rules, {r: c * n_files for r, c in rule_counts.items()}, rule_counts, n_files),
        "first_file": _shown_name(files[0], output_dir), "last_file": _shown_name(files[-1], output_dir),
    }


# =====================================================================
# PREVIEW (your own projects): what changes in the first file
# =====================================================================
def preview_changes(src, out, updates, per_rule=4):
    """[{"where", "before", "after"}] for the first few changed places of each rule."""
    changes = []
    if is_text_path(src):
        mod = text_module(src)
        a_data, b_data = mod.read_text(src), mod.read_text(out)
        if is_csv_path(src):
            a = csvf.parse(a_data, csvf.detect_delimiter(a_data))
            b = csvf.parse(b_data, csvf.detect_delimiter(b_data))
            enc = csvf.encoding_of(a_data)
            for r in txt_rules(updates):
                col, shown = int(r["col_from"]), 0
                for ri in range(int(r["line_from"]) - 1, min(int(r["line_to"]), len(a), len(b))):
                    if len(a[ri]) >= col and shown < per_rule:
                        changes.append({"where": f"Row {ri + 1}, column {col}",
                                        "before": csvf._text(a_data, a[ri][col - 1], enc),
                                        "after": csvf._text(b_data, b[ri][col - 1], csvf.encoding_of(b_data))})
                        shown += 1
        else:
            a, b = txt.split_lines(a_data), txt.split_lines(b_data)
            lines = []
            for r in txt_rules(updates):
                first = int(r["line_from"]) - 1
                lines += [li for li in range(first, min(int(r["line_to"]), first + per_rule, len(a), len(b)))
                          if li not in lines]
            for li in sorted(lines):
                x, y = a[li][0], b[li][0]
                p = 0
                while p < min(len(x), len(y)) and x[p] == y[p]:
                    p += 1
                q = 0
                while q < min(len(x), len(y)) - p and x[len(x) - 1 - q] == y[len(y) - 1 - q]:
                    q += 1
                if x[p:len(x) - q] != y[p:len(y) - q]:
                    changes.append({"where": f"Line {li + 1}, from column {p + 1}",
                                    "before": x[p:len(x) - q].decode("latin-1"),
                                    "after": y[p:len(y) - q].decode("latin-1")})
        return changes
    rules = _normalise_updates(updates)
    wanted = []
    for up in rules:
        rows = list(range(up["start"], min(up["end"], up["start"] + per_rule - 1) + 1))
        wanted += [(rr, up["col_idx"]) for rr in rows]
    max_row = max(rr for rr, _c in wanted)
    if is_xls_path(src):
        def grid(path):
            g = xls.preview(path, max_row)[0]
            return lambda rr, c: (g[rr - 1][c] if rr - 1 < len(g) and c < len(g[rr - 1]) else "")
    else:
        def grid(path):
            wb = openpyxl.load_workbook(path, read_only=True, data_only=False)
            ws = wb.active
            vals = {}
            for rr, row in enumerate(ws.iter_rows(min_row=1, max_row=max_row, values_only=True), start=1):
                vals[rr] = row
            wb.close()

            def get(rr, c):
                row = vals.get(rr) or ()
                v = row[c] if c < len(row) else None
                if hasattr(v, "strftime"):
                    return v.strftime("%d/%m/%Y")
                return "" if v is None else str(v)
            return get
    before, after = grid(src), grid(out)
    for rr, c in wanted:
        changes.append({"where": f"{get_column_letter(c + 1)}{rr}", "before": before(rr, c), "after": after(rr, c)})
    return changes


# =====================================================================
# UPDATE EXISTING FILES (task "Update file names / column data")
# =====================================================================
WHAT_NAMES, WHAT_DATA, WHAT_BOTH = "names", "data", "both"
SAVE_IN_PLACE, SAVE_COPIES = "in_place", "copies"
_TEMP_TAG = ".bulkgen_"


def _natural_key(name):
    return [int(t) if t.isdigit() else t.lower() for t in re.split(r"(\d+)", name)]


def _quick_sheet_info(path):
    """(last row, active sheet name) read cheaply: only the start of the sheet is unpacked."""
    with zipfile.ZipFile(path) as zf:
        names = set(zf.namelist())
        wb_xml = zf.read("xl/workbook.xml").decode("utf-8", "replace")
        rels = _rels_map(zf.read("xl/_rels/workbook.xml.rels").decode("utf-8", "replace")) \
            if "xl/_rels/workbook.xml.rels" in names else {}
        sheets = re.findall(r"<sheet\b[^>]*?/?>", wb_xml)
        m = re.search(r'<workbookView\b[^>]*\sactiveTab="(\d+)"', wb_xml)
        active = int(m.group(1)) if m else 0
        tag = sheets[active if active < len(sheets) else 0]
        rid = re.search(r'\s(?:\w+:)?id="([^"]+)"', tag)
        sheet_name = re.search(r'\sname="([^"]*)"', tag)
        part = _resolve_target("xl", rels[rid.group(1)][0]) if rid and rid.group(1) in rels else None
        rows = None
        if part in names:
            with zf.open(part) as fh:
                head = fh.read(65536).decode("utf-8", "replace")
            dm = re.search(r'<dimension\s+ref="[A-Z]+\d+(?::[A-Z]+(\d+))?"', head)
            if dm:
                rows = int(dm.group(1)) if dm.group(1) else 1
        return rows, (sheet_name.group(1) if sheet_name else "Sheet")


def scan_folder(folder, extension=".xlsx"):
    """Lists the files to update: {folder, files:[{name, size, rows, sheet | error}]}, sorted
    the way Windows Explorer sorts names. Excel's own lock files (~$...) are skipped."""
    folder = os.path.abspath(os.path.expanduser(str(folder).strip().strip('"').strip("'")))
    if not os.path.isdir(folder):
        raise TemplateError(f"This folder doesn't exist or can't be opened: {folder}")
    files = []
    any_file = extension == ANY_FILE
    for name in os.listdir(folder):
        path = os.path.join(folder, name)
        if (not os.path.isfile(path) or name.startswith("~$") or name.startswith(_TEMP_TAG)
                or (not any_file and not name.lower().endswith(extension.lower()))):
            continue
        if any_file and (name.startswith(".") or name.lower() in ("desktop.ini", "thumbs.db")
                         or other_file_error(name) or is_media_file(path)):
            continue
        info = {"name": name, "size": os.path.getsize(path)}
        try:
            if is_txt_path(path):
                info["rows"], info["sheet"] = len(txt.split_lines(txt.read_text(path))), None
            elif is_csv_path(path):
                data = csvf.read_text(path)
                info["rows"], info["sheet"] = len(csvf.parse(data, csvf.detect_delimiter(data))), None
            elif is_xls_path(path):
                info["rows"], info["sheet"] = xls.quick_info(path)
            else:
                info["rows"], info["sheet"] = _quick_sheet_info(path)
        except Exception:
            info["error"] = f"not a readable {extension} file"
        files.append(info)
    files.sort(key=lambda f: _natural_key(f["name"]))
    return {"folder": folder, "files": files}


def rule_range(update):
    """(start, end) of a rule with its own Start/End numbers (your own projects), else None."""
    rg = update.get("range") if update.get("txt") else (update.get("logic") or {}).get("range")
    if not rg:
        return None
    return int(rg["start"]), int(rg["end"])


def rule_skip(update):
    """Numbers to leave out ("use only free numbers"): [[first, last], ...], else None."""
    rg = update.get("range") if update.get("txt") else (update.get("logic") or {}).get("range")
    skip = rg.get("skip") if isinstance(rg, dict) else None
    return [[int(a), int(b)] for a, b in skip] if skip else None


@functools.lru_cache(maxsize=64)
def _free_range(start, end, skip):
    return pat.FreeRange(start, end, [list(x) for x in skip])


def rule_free(update):
    """The rule's FreeRange when it leaves out used numbers, else None."""
    rg, skip = rule_range(update), rule_skip(update)
    if not rg or not skip:
        return None
    return _free_range(rg[0], rg[1], tuple(tuple(x) for x in skip))


def rule_link(update):
    """The rule whose numbers this rule repeats ("Same numbers as"), else None."""
    link = update.get("link") if update.get("txt") else (update.get("logic") or {}).get("link")
    return None if link is None else int(link)


def check_ranges(updates, counts_per_file, n_files, labels=None):
    """Every rule with Start/End numbers must have enough numbers for all its cells in the batch.
    counts_per_file: {rule: cells per file} or a list of such dicts (one per file).
    A rule repeating another rule's numbers goes as far as that rule's numbers for the earlier
    files plus its own cells in the last file."""
    per = [counts_per_file] * n_files if isinstance(counts_per_file, dict) else list(counts_per_file)
    totals = {}
    for d in per:
        for r, c in d.items():
            totals[r] = totals.get(r, 0) + c
    needs = dict(totals)
    for r in totals:
        link = rule_link(updates[r])
        if link is not None and per:
            needs[r] = sum(d.get(link, 0) for d in per[:-1]) + per[-1].get(r, 0)
    for r, need in needs.items():
        rg = rule_range(updates[r])
        link = rule_link(updates[r])
        fr = rule_free(updates[r if link is None else link])
        if fr is not None and need > fr.free_count:
            what = (labels or {}).get(r) or f"Rule {r + 1}"
            raise TemplateError(f"{what} needs {need:,} numbers ({n_files:,} file(s)) but only {fr.free_count:,} numbers "
                                f"from {rg[0]} to {rg[1]} are not used yet. Change its Start or End number.")
        if rg and need > pat.range_size(*rg):
            what = (labels or {}).get(r) or f"Rule {r + 1}"
            raise TemplateError(f"{what} needs {need:,} numbers ({n_files:,} file(s)) but {rg[0]} to {rg[1]} "
                                f"has only {pat.range_size(*rg):,}. Change its Start or End number.")
    return totals


def ranges_used(updates, totals, counts=None, n_files=None):
    """{rule: [first number, last number]} of the rules with Start/End numbers. A rule repeating
    another rule's numbers goes as far as that rule's numbers for the earlier files plus its own
    cells in the last file."""
    out = {}
    for r, need in totals.items():
        rg = rule_range(updates[r])
        if not rg or not need:
            continue
        link = rule_link(updates[r])
        if link is not None:
            if isinstance(counts, dict) and n_files:
                need = (n_files - 1) * counts.get(link, 0) + counts.get(r, 0)
            elif isinstance(counts, list) and counts:
                need = sum(d.get(link, 0) for d in counts[:-1]) + counts[-1].get(r, 0)
            else:
                continue
        step = pat.range_step(*rg)
        fr = rule_free(updates[r if link is None else link])
        out[r] = [fr.at(0), fr.at(need - 1)] if fr is not None else [rg[0], rg[0] + (need - 1) * step]
    return out


def range_starts(updates, before):
    """{rule: (number of the file's first cell, step)} given how many cells of each rule came
    in the files before it."""
    out = {}
    for r, up in enumerate(updates):
        rg = rule_range(up)
        if rg:
            step = pat.range_step(*rg)
            link = rule_link(up)
            q0 = before.get(r if link is None else link, 0)
            fr = rule_free(up if link is None else updates[link])
            out[r] = pat.FreeFrom(fr, q0) if fr is not None else (rg[0] + q0 * step, step)
    return out


def _normalise_updates(updates):
    return [
        {**u, "col": str(u["col"]).strip().upper(),
         "col_idx": column_index_from_string(str(u["col"]).strip().upper()) - 1,
         "start": int(u["start"]), "end": int(u["end"])}
        for u in updates
    ]


_FIT_CACHE = {}   # per worker process: the packing choice that made the previous file fit


def build_updated_parts(src_path, updates, txn_start, file_no=None, index=None, replaces=None):
    """The package of one existing file with the column rules applied, packed so the file
    comes out exactly the size it was. Returns (parts, pad, txn_count, sheet_name, exact)."""
    base = prepare_base(src_path, updates, replaces)
    raw = _read_raw_parts(src_path)
    originals = base.pop("originals")
    entries = []
    for name, data in base["parts"]:
        if data is None:
            chunks, slots = base["templated"][name]
            pieces = [None] * (len(chunks) + len(slots))
            pieces[0::2] = chunks
            pieces[1::2] = pat.fill_many(pat.read_tokens(slots), txn_start, file_no, index)
            entries.append((name, "".join(pieces).encode("utf-8")))
        elif name in raw and data == originals.get(name):
            entries.append((name, None))
        else:
            entries.append((name, data))
    parts, pad, exact = fit_parts(entries, raw, originals, os.path.getsize(src_path), margin=0, cache=_FIT_CACHE)
    return parts, pad, base["txn_count"], base["sheet_name"], exact


def update_single_file(task):
    """One file. task = (index, source_path, final_path, restore_path, txn_start, delete_source)
    Writes to a temporary file first and only then swaps it in, so a failure never leaves a
    half-written file. On failure a renamed source is put back under its original name."""
    idx, src, final, restore, txn_start, delete_src, file_no = task
    s = _SHARED
    size_before = os.path.getsize(src)
    out = {"index": idx, "old": os.path.basename(restore), "new": os.path.basename(final), "path": final,
           "size_before": size_before, "size_after": None, "error": None, "sheet": None}
    tmp = final + ".bulkgen.tmp"
    try:
        os.makedirs(os.path.dirname(final), exist_ok=True)
        if s["data"] and is_text_path(src):
            mod = text_module(src)
            with open(tmp, "wb") as f:
                f.write(mod.Plan(text_with_replaces(src, s.get("replaces")), s["updates"]).build(txn_start, file_no, idx + 1))
            os.replace(tmp, final)
            if delete_src and os.path.abspath(src) != os.path.abspath(final):
                os.remove(src)
        elif s["data"] and is_xls_path(src):
            with open(src, "rb") as f:
                file_bytes = f.read()
            plan = xls_plan(file_bytes, s["updates"], s.get("replaces"))
            out["sheet"] = plan.sheet_name
            with open(tmp, "wb") as f:
                f.write(_xls_call(xls.write_file, plan, txn_start, None, file_no, idx + 1))
            os.replace(tmp, final)
            if delete_src and os.path.abspath(src) != os.path.abspath(final):
                os.remove(src)
        elif s["data"]:
            parts, pad, _count, sheet, _exact = build_updated_parts(src, s["updates"], txn_start, file_no, idx + 1,
                                                                    s.get("replaces"))
            out["sheet"] = sheet
            _write_zip(tmp, parts, s["dtime"], s["ddate"], pad)
            os.replace(tmp, final)
            if delete_src and os.path.abspath(src) != os.path.abspath(final):
                os.remove(src)
        elif s["copies"]:
            shutil.copy2(src, tmp)
            os.replace(tmp, final)
        else:
            os.replace(src, final)          # rename only: the file itself is untouched
        out["size_after"] = os.path.getsize(final)
    except Exception as e:
        out["error"] = _friendly_error(e)
        try:
            if os.path.exists(tmp):
                os.remove(tmp)
            if src != restore and os.path.exists(src) and not os.path.exists(restore):
                os.replace(src, restore)    # put the original name back
        except Exception:
            pass
    return out


def _friendly_error(e):
    if isinstance(e, PermissionError):
        return "file is open in another program (close it in Excel) or the folder is read-only"
    if isinstance(e, (TemplateError, TrackerError)):
        return str(e)
    return f"{type(e).__name__}: {e}"


def text_with_replaces(path, replaces):
    """A text or .csv file's bytes with find and replace applied (unchanged without rules)."""
    mod = text_module(path)
    data = mod.read_text(path)
    if not replaces:
        return data
    try:
        return (rsup.replace_csv_bytes if mod is csvf else rsup.replace_text_bytes)(data, replaces)
    except rsup.ReplaceError as e:
        raise TemplateError(str(e))


def count_replace(path, rule):
    """(matches where the rule would replace, matches anywhere) in one file. For Excel files:
    the text cells of the sheet that was open when the file was saved."""
    try:
        if is_text_path(path):
            mod = text_module(path)
            data = mod.read_text(path)
            return (rsup.count_csv_bytes if mod is csvf else rsup.count_text_bytes)(data, rule)
        if is_xls_path(path):
            with open(path, "rb") as f:
                return rsup.count_cells(_xls_call(xls.text_cells, f.read()), rule)
        entries, sheet_part, _name = load_template_package(path)
        by_name = dict(entries)
        sst_name = next((n for n in by_name if n.startswith("xl/") and n.endswith("sharedStrings.xml")), None)
        cells = xlsx_text_cells(by_name[sheet_part].decode("utf-8"), by_name[sst_name].decode("utf-8") if sst_name else "")
        return rsup.count_cells(cells, rule)
    except rsup.ReplaceError as e:
        raise TemplateError(str(e))


def run_update(folder, file_names, what, naming_prefix, updates, tracker_dir,
               save_mode, output_dir=None, parallel=True, progress_cb=None, stage_cb=None, replaces=None,
               name_replaces=None):
    """
    Updates existing files.
      what: "names" (new file names only, contents byte-for-byte unchanged),
            "data"  (apply the column rules, names unchanged), or "both".
      save_mode: "in_place" (replace the files in their folder) or "copies" (write updated
            copies to output_dir and leave the originals alone).
    New names use the naming prefix + the project's file-number counter, in the order the
    files are listed (as Windows Explorer sorts them). TxnIDs come from the project's counter.
    """
    stage = stage_cb or (lambda _t: None)
    t0 = time.time()
    if what not in (WHAT_NAMES, WHAT_DATA, WHAT_BOTH):
        raise TemplateError("Choose what to update: file names, data, or both.")
    if save_mode not in (SAVE_IN_PLACE, SAVE_COPIES):
        raise TemplateError("Choose where to save: in the same folder, or copies in another folder.")
    renaming, data = what in (WHAT_NAMES, WHAT_BOTH), what in (WHAT_DATA, WHAT_BOTH)
    replaces = list(replaces or []) if data else []
    name_replaces = list(name_replaces or []) if not renaming else []
    if name_replaces:
        problems = rsup.name_problems(list(file_names), name_replaces)
        if problems:
            raise TemplateError(" ".join(problems))
    renamed = bool(name_replaces) and rsup.new_names(list(file_names), name_replaces) != list(file_names)
    content = bool(updates) or bool(replaces)        # anything to change inside the files
    copies = save_mode == SAVE_COPIES
    folder = os.path.abspath(folder)
    sources = [os.path.join(folder, n) for n in file_names]
    missing = [os.path.basename(p) for p in sources if not os.path.isfile(p)]
    if missing:
        raise TemplateError(f"{len(missing)} file(s) are no longer in the folder, e.g. {missing[0]}. Search the folder again.")
    n = len(sources)
    if not n:
        raise TemplateError("There are no files to update.")
    is_txt = bool(file_names) and is_text_path(file_names[0])
    counts, p_counts, p_per, r_counts = None, None, 0, []
    if is_txt:
        mod = text_module(file_names[0])
        if data:
            rules = txt_rules(updates) if (updates or not (replaces or name_replaces)) else []
            errors = mod.validate_rules(rules, Tracker(tracker_dir, kind=tracker_kind(file_names[0])).peek()[1]) if rules else []
            if errors:
                raise TemplateError(" ".join(errors))
            texts = [text_with_replaces(p, replaces) for p in sources] if replaces else None
            src = (lambda i, p: texts[i]) if texts else (lambda i, p: mod.read_text(p))
            counts = [mod.count_slots(src(i, p), rules) for i, p in enumerate(sources)]
            p_counts = [mod.count_slots(src(i, p), rules, True) for i, p in enumerate(sources)]
            r_counts = [mod.rule_slots(src(i, p), rules) for i, p in enumerate(sources)]
            texts = None
            updates = rules
        else:
            updates = []
        per_file = 0
    else:
        updates = _normalise_updates(updates) if data else []
        per_file = txn_ids_per_file(updates) if data else 0
        p_per = txn_ids_per_file(updates, True) if data else 0
        per_rule = {r: u["end"] - u["start"] + 1 for r, u in enumerate(updates)
                    if rule_range(u) and any(pat.n_roles((u.get("logic") or {}).get("pattern", "")))}
        r_counts = [per_rule] * n if per_rule else []
    r_totals = check_ranges(updates, r_counts, n) if r_counts else {}
    spec = naming_spec(naming_prefix)
    same_name = renaming and spec["mode"] == "same"
    prefix_fn = renaming and prefix_file_numbers(naming_prefix)
    if same_name and not copies and any(os.sep in x for x in planned_names(
            naming_prefix, n, [os.path.splitext(f)[1] for f in file_names], [1] * n)):
        raise TemplateError("Giving every file the same name needs copies in another folder "
                            "(each file goes in its own subfolder). Choose 'Save copies', or add {i} to the name.")
    dest_dir = os.path.abspath(output_dir) if copies else folder
    if copies:
        if os.path.normcase(dest_dir) == os.path.normcase(folder):
            raise TemplateError("For copies, choose a different folder from the one the files are in.")
        os.makedirs(dest_dir, exist_ok=True)

    tracker = Tracker(tracker_dir, kind=tracker_kind(file_names[0]) if file_names else "excel")

    def final_names(fn_numbers):
        if renaming:
            exts = [os.path.splitext(f)[1] for f in file_names]
            return planned_names(naming_prefix, n, exts, fn_numbers)
        if name_replaces:
            return rsup.new_names(list(file_names), name_replaces)
        return list(file_names)

    def clashes(names):
        batch = {os.path.normcase(p) for p in sources} if not copies else set()
        out = []
        for nm in names:
            p = os.path.join(dest_dir, nm)
            if os.path.exists(p) and os.path.normcase(p) not in batch:
                out.append(nm)
        return out

    # Check for name clashes before taking any numbers
    stage("Checking file names...")
    own_fn = range_file_numbers(naming_prefix, n) if renaming and not same_name else None
    fn_peek = file_numbers_next(tracker, naming_prefix) if renaming else tracker.peek()[0]
    planned = final_names(own_fn or [fn_peek - i for i in range(n)])
    if len({os.path.normcase(x) for x in planned}) != n:
        raise TemplateError("Two files would end up with the same name.")
    found = clashes(planned)
    if found:
        raise TemplateError(f"{len(found)} new file name(s) already exist in the destination folder, "
                            f"e.g. {found[0]}. Choose another prefix or folder.")

    # Reserve numbers (counters move past the whole batch before anything changes)
    stage("Reserving numbers from tracker...")
    txn_total = sum(counts) if counts else None
    p_total = sum(p_counts) if p_counts else n * p_per
    fn_numbers, txn_base = tracker.reserve(n, per_file, file_numbers=renaming and not same_name and not own_fn,
                                           txn_total=txn_total, p_total=p_total, prefix_file_numbers=prefix_fn)
    if own_fn:
        fn_numbers = own_fn
    p_base = tracker.p_start
    starts, before = [], {}
    for i in range(n):
        p_start = (p_base - (sum(p_counts[:i]) if p_counts else i * p_per)) if p_total else None
        n_start = txn_base - (sum(counts[:i]) if counts else i * per_file)
        if r_counts:
            starts.append(pat.Starts(n_start, p_start, range_starts(updates, before)))
            for r, c in r_counts[i].items():
                before[r] = before.get(r, 0) + c
        else:
            starts.append(pat.start_at(n_start, p_start))
    names = final_names(fn_numbers)
    found = clashes(names)                      # numbers moved meanwhile? check again
    if found:
        raise TemplateError(f"{len(found)} new file name(s) already exist, e.g. {found[0]}.")

    # In-place renames go through temporary names first, so a new name can never land on
    # another file of the same batch that hasn't been processed yet.
    stage("Preparing files...")
    tasks, early_errors = [], []
    token = uuid.uuid4().hex[:8]
    for i, src in enumerate(sources):
        final = os.path.join(dest_dir, names[i])
        txn_start = starts[i]
        file_no = fn_numbers[i] if renaming and not same_name else i + 1
        if (renaming or renamed) and not copies:
            tmp_src = os.path.join(folder, f"{_TEMP_TAG}{token}_{i}{os.path.splitext(src)[1]}")
            try:
                os.replace(src, tmp_src)
            except Exception as e:
                early_errors.append({"index": i, "old": file_names[i], "new": names[i],
                                     "size_before": os.path.getsize(src), "size_after": None,
                                     "error": _friendly_error(e), "sheet": None})
                continue
            tasks.append((i, tmp_src, final, src, txn_start, True, file_no))
        else:
            tasks.append((i, src, final, src, txn_start, False, file_no))

    stage("Updating files..." if data and content else "Renaming files...")
    t1 = time.time()
    dtime, ddate = _dos_datetime()
    shared = {"data": data and content, "copies": copies, "updates": updates, "dtime": dtime, "ddate": ddate, "replaces": replaces}
    results = list(early_errors)
    if progress_cb and results:
        progress_cb(len(results), n)
    cores = 1
    if data and content and tasks:
        def got(res):
            results.append(res)
            if progress_cb:
                progress_cb(len(results), n)
        cores = _run_tasks(update_single_file, tasks, shared, parallel,
                           max(os.path.getsize(p) for p in sources), got)
    done = {r["index"] for r in results}
    if any(t[0] not in done for t in tasks):
        _init_worker(shared)
        for t in tasks:
            if t[0] in done:
                continue
            results.append(update_single_file(t))
            if progress_cb:
                progress_cb(len(results), n)
    step_work = time.time() - t1

    results.sort(key=lambda r: r["index"])
    ok = [r for r in results if not r["error"]]
    failed = [r for r in results if r["error"]]
    diffs = [r["size_after"] - r["size_before"] for r in ok]
    sheets = sorted({r["sheet"] for r in ok if r["sheet"]})
    return {
        "mode": "update", "what": what, "save_mode": save_mode,
        "files": [r["path"] for r in ok],
        "output_dir": dest_dir, "source_dir": folder,
        "updated": len(ok), "failed": [{"name": r["old"], "error": r["error"]} for r in failed],
        "renames": [[r["old"], os.path.relpath(r["path"], dest_dir)] for r in ok[:5]] if renaming or renamed else [],
        "size_before_total": sum(r["size_before"] for r in ok),
        "size_after_total": sum(r["size_after"] for r in ok),
        "size_diff_min": min(diffs) if diffs else 0, "size_diff_max": max(diffs) if diffs else 0,
        "exact_size": sum(1 for d in diffs if d == 0),
        "max_diff_pct": max((abs(d) / r["size_before"] * 100 for d, r in zip(diffs, ok)), default=0),
        "sheet_name": ", ".join(sheets) if sheets else None,
        "step1": 0.0, "step2": 0.0, "step3": step_work, "total": time.time() - t0, "cores": cores,
        "txn_range": ([txn_base, txn_base - txn_total + 1] if txn_total else
                      [txn_base, txn_base - n * per_file + 1] if per_file else None),
        "prefix_range": [p_base, p_base - p_total + 1] if p_total else None,
        "fn_range": [fn_numbers[0], fn_numbers[-1]] if renaming and not same_name else None,
        "rule_ranges": ranges_used(updates, r_totals, r_counts, n),
        "first_file": os.path.relpath(ok[0]["path"], dest_dir) if ok else None,
        "last_file": os.path.relpath(ok[-1]["path"], dest_dir) if ok else None,
    }

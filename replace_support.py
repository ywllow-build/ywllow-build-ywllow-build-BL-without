"""
replace_support.py: find and replace for the update task.

A replace rule (sent by the page):
    {"find": "ABC", "with": "XYZ", "case": True, "whole": False,
     "where": "all" | "range", "col": "B" (Excel) or 3 (.csv), "from": 2, "to": 100,
     "limit": 0}
  case   True: upper/lower case must match exactly. False: any case.
  whole  True: only whole words ("ABC" does not match inside "ABCD").
  where  "all": the whole sheet (Excel) or the whole file (text files).
         "range": Excel/.csv one column, rows from..to; other text files lines from..to.
  limit  0: replace every match. N: only the first N matches in each file, top to bottom.

Everything that is not a match stays exactly as it was.
"""
import re

import txt_support as txt
import csv_support as csvs


class ReplaceError(Exception):
    """A message for the person using the app."""


MAX_FIND = 500


def clean_rules(raw):
    """The replace rules from the page, checked. Returns (rules, errors)."""
    rules, errors = [], []
    for i, r in enumerate(raw or []):
        if not isinstance(r, dict):
            continue
        n = f"Find and replace {i + 1}"
        find = str(r.get("find") or "")
        if not find:
            errors.append(f"{n}: type the text to find.")
            continue
        if len(find) > MAX_FIND:
            errors.append(f"{n}: the text to find is too long (at most {MAX_FIND} characters).")
            continue
        if any(ch in find or ch in str(r.get("with") or "") for ch in ("\r", "\n")):
            errors.append(f"{n}: the text can't contain line breaks.")
            continue
        where = "range" if r.get("where") == "range" else "all"
        rule = {"find": find, "with": str(r.get("with") or ""), "case": r.get("case", True) is not False,
                "whole": bool(r.get("whole")), "where": where, "limit": 0}
        try:
            rule["limit"] = max(0, int(r.get("limit") or 0))
        except (TypeError, ValueError):
            errors.append(f"{n}: 'only the first' must be a whole number.")
            continue
        if where == "range":
            try:
                a, b = int(r.get("from")), int(r.get("to"))
            except (TypeError, ValueError):
                errors.append(f"{n}: rows/lines must be whole numbers.")
                continue
            if a < 1 or b < a:
                errors.append(f"{n}: the first row/line must be 1 or more and not after the last.")
                continue
            rule["from"], rule["to"] = a, b
            col = r.get("col")
            if col not in (None, ""):
                rule["col"] = col
        rules.append(rule)
    return rules, errors


def matcher(rule):
    """The compiled search for one rule."""
    body = re.escape(rule["find"])
    if rule.get("whole"):
        body = r"(?<!\w)" + body + r"(?!\w)"
    return re.compile(body, 0 if rule.get("case", True) else re.IGNORECASE)


class Counter:
    """Replaces in one file, rule by rule, keeping each rule's 'only the first N' count."""

    def __init__(self, rules):
        self.rules = [(r, matcher(r)) for r in rules]
        self.left = {i: r["limit"] for i, (r, _m) in enumerate(self.rules)}
        self.done = {i: 0 for i in range(len(self.rules))}

    def apply(self, i, text):
        """text with rule i applied (respecting its limit)."""
        rule, rx = self.rules[i]
        if rule["limit"] and self.left[i] <= 0:
            return text
        count = self.left[i] if rule["limit"] else 0
        new, made = rx.subn(lambda m: rule["with"], text, count=count)
        if made:
            self.done[i] += made
            if rule["limit"]:
                self.left[i] -= made
        return new


def count_in(text, rule, rx=None):
    return len((rx or matcher(rule)).findall(text))


# ---------------------------------------------------------------- text files (.txt, .dat, .in, others)
def _encoding(data):
    try:
        data.decode("utf-8")
        return "utf-8"
    except UnicodeDecodeError:
        return "latin-1"


def _encode(text, enc, rule):
    try:
        return text.encode(enc)
    except UnicodeEncodeError:
        raise ReplaceError(f'"{rule["with"]}" has characters this file can\'t store (it isn\'t saved as UTF-8).')


def _line_in(rule, n):
    return rule["where"] == "all" or rule["from"] <= n <= rule["to"]


def replace_text_bytes(data, rules):
    """A text file with the rules applied. Line endings and everything else are kept."""
    if not rules:
        return data
    enc = _encoding(data)
    lines = txt.split_lines(data)
    c = Counter(rules)
    out = []
    for n, (body, eol) in enumerate(lines, 1):
        text = None
        for i, (rule, _rx) in enumerate(c.rules):
            if not _line_in(rule, n):
                continue
            if text is None:
                text = body.decode(enc)
            text = c.apply(i, text)
        if text is None:
            out.append(body + eol)
        else:
            nb = _encode(text, enc, c.rules[0][0])
            out.append((nb if nb != body else body) + eol)
    return b"".join(out)


def count_text_bytes(data, rule):
    """(matches where the rule applies, matches anywhere in the file)."""
    enc = _encoding(data)
    rx = matcher(rule)
    inside = everywhere = 0
    for n, (body, _eol) in enumerate(txt.split_lines(data), 1):
        k = len(rx.findall(body.decode(enc, "replace")))
        everywhere += k
        if _line_in(rule, n):
            inside += k
    return _limited(inside, rule), everywhere


# ---------------------------------------------------------------- .csv (field by field, quoting kept valid)
def _csv_col(rule):
    try:
        return int(rule["col"]) - 1 if rule["where"] == "range" and rule.get("col") not in (None, "") else None
    except (TypeError, ValueError):
        raise ReplaceError("For a .csv file, the column is a number (1 for the first column).")


def _field_out(text, quoted, delim, enc, rule):
    if not quoted and (delim.decode("latin-1") in text or '"' in text or "\n" in text or "\r" in text):
        quoted = True
    raw = _encode(text.replace('"', '""') if quoted else text, enc, rule)
    return b'"' + raw + b'"' if quoted else raw


def replace_csv_bytes(data, rules):
    if not rules:
        return data
    delim = csvs.detect_delimiter(data)
    enc = csvs.encoding_of(data)
    recs = csvs.parse(data, delim)
    c = Counter(rules)
    cols = [_csv_col(r) for r, _rx in c.rules]
    edits = []                                   # (start, end, new bytes) in the file
    for n, rec in enumerate(recs, 1):
        for k, f in enumerate(rec):
            text = None
            for i, (rule, _rx) in enumerate(c.rules):
                if rule["where"] == "range" and not (rule["from"] <= n <= rule["to"]):
                    continue
                if cols[i] is not None and cols[i] != k:
                    continue
                if text is None:
                    text = csvs._text(data, f, enc)
                    old = text
                text = c.apply(i, text)
            if text is not None and text != old:
                s, e, quoted = f
                if quoted:
                    s, e = s - 1, e + 1                  # include the quotes
                edits.append((s, e, _field_out(text, quoted, delim, enc, c.rules[0][0])))
    if not edits:
        return data
    out, p = [], 0
    for s, e, nb in edits:
        out.append(data[p:s])
        out.append(nb)
        p = e
    out.append(data[p:])
    return b"".join(out)


def count_csv_bytes(data, rule):
    delim = csvs.detect_delimiter(data)
    enc = csvs.encoding_of(data)
    rx = matcher(rule)
    col = _csv_col(rule)
    inside = everywhere = 0
    for n, rec in enumerate(csvs.parse(data, delim), 1):
        for k, f in enumerate(rec):
            m = len(rx.findall(csvs._text(data, f, enc)))
            everywhere += m
            if (rule["where"] == "all" or rule["from"] <= n <= rule["to"]) and (col is None or col == k):
                inside += m
    return _limited(inside, rule), everywhere


# ---------------------------------------------------------------- Excel cells (both .xlsx and .xls)
def col_index(letter):
    s = str(letter or "").strip().upper()
    if not s.isalpha():
        raise ReplaceError("Type the column as a letter (A, B … AA).")
    n = 0
    for ch in s:
        n = n * 26 + ord(ch) - 64
    return n - 1


def cell_changes(cells, rules):
    """cells: {(row 1-based, col 0-based): text} of the sheet's text cells.
    Returns {(row, col): new text} for the cells the rules change."""
    if not rules:
        return {}
    c = Counter(rules)
    cols = [col_index(r["col"]) if r["where"] == "range" and r.get("col") not in (None, "") else None
            for r, _rx in c.rules]
    out = {}
    for (row, col) in sorted(cells):
        text = cells[(row, col)]
        new = text
        for i, (rule, _rx) in enumerate(c.rules):
            if rule["where"] == "range" and not (rule["from"] <= row <= rule["to"]):
                continue
            if cols[i] is not None and cols[i] != col:
                continue
            new = c.apply(i, new)
        if new != text:
            out[(row, col)] = new
    return out


def count_cells(cells, rule):
    rx = matcher(rule)
    col = col_index(rule["col"]) if rule["where"] == "range" and rule.get("col") not in (None, "") else None
    inside = everywhere = 0
    for (row, c), text in cells.items():
        m = len(rx.findall(text))
        everywhere += m
        if (rule["where"] == "all" or rule["from"] <= row <= rule["to"]) and (col is None or col == c):
            inside += m
    return _limited(inside, rule), everywhere


def _limited(n, rule):
    return min(n, rule["limit"]) if rule.get("limit") else n


# ---------------------------------------------------------------- file names
_BAD_NAME = re.compile(r'[\\/:*?"<>|\x00-\x1f]')


def new_names(file_names, rules):
    """The names after find and replace. The extension is never changed; each name counts as
    one file for 'only the first N'."""
    out = []
    for name in file_names:
        stem, dot, ext = name.rpartition(".") if "." in name else (name, "", "")
        c = Counter(rules)
        for i in range(len(c.rules)):
            stem = c.apply(i, stem)
        out.append(stem + dot + ext)
    return out


def name_problems(file_names, rules):
    """Messages for names the rules would break (empty, not allowed, or the same as another)."""
    if not rules:
        return []
    names = new_names(file_names, rules)
    out, seen = [], {}
    for old, new in zip(file_names, names):
        stem = new.rpartition(".")[0] if "." in new else new
        if not stem.strip() or not stem.strip(" ."):
            out.append(f'"{old}" would have no name left.')
        elif _BAD_NAME.search(new):
            out.append(f"\"{new}\" has a character Windows doesn't allow in file names ( \\ / : * ? \" < > | ).")
        elif new.endswith((" ", ".")):
            out.append(f"\"{new}\" ends with a space or a dot, which Windows doesn't allow.")
        key = new.lower()
        if key in seen and seen[key] != old:
            out.append(f'"{seen[key]}" and "{old}" would both be called "{new}".')
        seen.setdefault(key, old)
        if len(out) >= 5:
            break
    return out

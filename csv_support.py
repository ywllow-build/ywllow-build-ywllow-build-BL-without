"""
csv_support.py - CSV files for the Bulk File Generator.

Works on the raw text, never through Excel, so every value keeps its exact text. The person
picks a column (field number) and a row range and says what goes there: a unique TxnID
(prefix + tracker number, zero-padded to a fixed width), text, or a date. Only those fields
change; separators, quotes, empty fields and line endings stay as in the template.
"""
import datetime

import patterns as pat

TXN, TEXT, DATE, PATTERN = "txn", "text", "date", "pattern"
DELIMITERS = (b",", b";", b"|", b"\t")

DATE_FORMATS = {
    "dd/mm/yyyy": "%d/%m/%Y", "dd-mm-yyyy": "%d-%m-%Y", "dd.mm.yyyy": "%d.%m.%Y",
    "mm/dd/yyyy": "%m/%d/%Y", "yyyy-mm-dd": "%Y-%m-%d", "yyyy/mm/dd": "%Y/%m/%d",
    "ddmmyyyy": "%d%m%Y", "yyyymmdd": "%Y%m%d", "dd/mm/yy": "%d/%m/%y", "ddmmyy": "%d%m%y",
    "yymmdd": "%y%m%d",
}


class CsvError(Exception):
    pass


def read_text(path):
    with open(path, "rb") as f:
        data = f.read()
    if b"\0" in data[:65536]:
        raise CsvError("This doesn't look like a CSV file.")
    return data


def detect_delimiter(data):
    first = data.split(b"\n", 1)[0]
    counts = {d: _outside_quotes(first).count(d) for d in DELIMITERS}
    best = max(counts, key=counts.get)
    return best if counts[best] else b","


def _outside_quotes(line):
    out, q = bytearray(), False
    for ch in line:
        if ch == 34:
            q = not q
        elif not q:
            out.append(ch)
    return bytes(out)


def encoding_of(data):
    try:
        data.decode("utf-8")
        return "utf-8"
    except UnicodeDecodeError:
        return "latin-1"


def parse(data, delim):
    """Records as lists of fields; a field is (start, end, quoted) in bytes, the span of its
    content without the surrounding quotes. Quoted fields may hold separators and line breaks."""
    records = []
    n = len(data)
    d = delim[0]
    p = 0
    while p < n:
        nl = data.find(b"\n", p)
        end = n if nl < 0 else nl
        line_end = end - 1 if end > p and data[end - 1] == 13 else end
        if data.find(b'"', p, end) < 0:
            fields, s = [], p
            while True:
                k = data.find(delim, s, line_end)
                if k < 0:
                    fields.append((s, line_end, False))
                    break
                fields.append((s, k, False))
                s = k + 1
            records.append(fields)
            p = end + 1
            continue
        fields = []
        i = p
        while True:
            if i < n and data[i] == 34:
                j, start = i + 1, i + 1
                while True:
                    q = data.find(b'"', j)
                    if q < 0:
                        raise CsvError("A quoted value is never closed.")
                    if q + 1 < n and data[q + 1] == 34:
                        j = q + 2
                        continue
                    break
                fields.append((start, q, True))
                i = q + 1
                while i < n and data[i] not in (d, 10, 13):
                    i += 1
            else:
                j = i
                while j < n and data[j] not in (d, 10, 13):
                    j += 1
                fields.append((i, j, False))
                i = j
            if i < n and data[i] == d:
                i += 1
                continue
            if i < n and data[i] == 13:
                i += 1
            if i < n and data[i] == 10:
                i += 1
            break
        records.append(fields)
        p = i
    return records


def _text(data, f, enc):
    raw = data[f[0]:f[1]]
    if f[2]:
        raw = raw.replace(b'""', b'"')
    return raw.decode(enc, "replace")


def view(data, start=1, count=200):
    delim = detect_delimiter(data)
    enc = encoding_of(data)
    recs = parse(data, delim)
    a = max(1, start)
    rows = [[_text(data, f, enc) for f in rec] for rec in recs[a - 1:a - 1 + count]]
    return {"rows": rows, "start": a, "record_count": len(recs), "line_count": len(recs),
            "field_counts": [len(r) for r in recs], "size": len(data),
            "delimiter": {b",": ",", b";": ";", b"|": "|", b"\t": "tab"}[delim]}


def format_date(iso, fmt):
    if fmt not in DATE_FORMATS:
        raise CsvError(f"Unknown date format {fmt}.")
    return datetime.date.fromisoformat(iso).strftime(DATE_FORMATS[fmt])


def _int(rule, key):
    try:
        return int(rule.get(key))
    except (TypeError, ValueError):
        return None


def validate_rules(rules, txn_next=None):
    errors = []
    if not rules:
        return ["Choose at least one column to change."]
    seen = []
    for i, r in enumerate(rules, start=1):
        tag = f"Column rule {i}"
        rf, rt, col = (_int(r, k) for k in ("line_from", "line_to", "col_from"))
        if None in (rf, rt, col) or min(rf, rt, col) < 1:
            errors.append(f"{tag}: rows and column must be whole numbers from 1.")
            continue
        if rf > rt:
            errors.append(f"{tag}: the first row is after the last row.")
        kind = r.get("type")
        if kind == TXN:
            width = _int(r, "width")
            prefix = str(r.get("prefix") or "")
            if r.get("free") and not width:
                pass                      # your own projects: no length, prefix + number as is
            elif not width or width < 1:
                errors.append(f"{tag}: set the TxnID length.")
            elif txn_next is not None:
                digits = len(str(txn_next))
                room = width - digits
                if room < 0:
                    errors.append(f"{tag}: the TxnID length is {width} but the tracker number {txn_next} "
                                  f"has {digits} digits, so it doesn't fit.")
                elif len(prefix) > room:
                    errors.append(f"{tag}: the prefix can be at most {room} characters "
                                  f"({width} long - {digits} tracker digits).")
            if any(c in prefix for c in "\r\n"):
                errors.append(f"{tag}: the prefix can't contain line breaks.")
        elif kind == PATTERN:
            if not r.get("free"):
                errors.append(f"{tag}: patterns are available in your own projects (Create a project).")
            else:
                err = pat.validate(str(r.get("value") or ""))
                if err:
                    errors.append(f"{tag}: pattern: {err}")
        elif kind == TEXT:
            if any(c in str(r.get("value") or "") for c in "\r\n"):
                errors.append(f"{tag}: the text can't contain line breaks.")
        elif kind == DATE:
            try:
                format_date(str(r.get("date") or ""), str(r.get("format") or ""))
            except (CsvError, ValueError):
                errors.append(f"{tag}: pick a date and a date format.")
        else:
            errors.append(f"{tag}: choose TxnID, text or date.")
        for j, (rf2, rt2, col2) in seen:
            if col == col2 and rf <= rt2 and rf2 <= rt:
                errors.append(f"Column rules {j} and {i} change the same cells.")
        seen.append((i, (rf, rt, col)))
    return errors


def _field_bytes(value, quoted, delim, enc):
    raw = value.encode(enc, "replace")
    if quoted or any(ch in raw for ch in (delim, b'"', b"\n", b"\r")):
        return b'"' + raw.replace(b'"', b'""') + b'"', True
    return raw, False


class Plan:
    """The template cut into fixed pieces around the cells that change; TxnID cells are
    filled per file, text and dates are written once."""

    def __init__(self, data, rules):
        delim = detect_delimiter(data)
        enc = encoding_of(data)
        if enc == "latin-1" and any(r.get("free") for r in rules):
            enc = "cp1252"
        recs = parse(data, delim)
        self.size = len(data)
        self.delim = delim
        self.skipped = 0
        self.enc = enc
        edits = []                    # (start, end, bytes) or (start, end, (kind, ...))
        for rule_i, r in enumerate(rules):
            rf, rt, col = int(r["line_from"]), int(r["line_to"]), int(r["col_from"])
            own = rule_i if r.get("range") else None
            if r["type"] == DATE:
                fixed = format_date(r["date"], r["format"])
            elif r["type"] == TEXT:
                fixed = str(r.get("value") or "")
            for ri in range(rf - 1, min(rt, len(recs))):
                rec = recs[ri]
                if len(rec) < col:
                    self.skipped += 1
                    continue
                s, e, quoted = rec[col - 1]
                if quoted:
                    s, e = s - 1, e + 1
                if r["type"] == TXN:
                    w = _int(r, "width")
                    edits.append((s, e, ("txn", str(r.get("prefix") or ""), w if w and w > 0 else None, quoted)))
                elif r["type"] == PATTERN:
                    edits.append((s, e, ("pat", str(r.get("value") or ""), ri + 1, quoted, own)))
                else:
                    edits.append((s, e, _field_bytes(fixed, quoted, delim, enc)[0]))
        edits.sort(key=lambda x: x[0])
        self.pieces, self.slots = [], []      # slot: (text with per-file markers, width or None, quoted)
        buf, p, k, kp, rk = bytearray(), 0, 0, 0, {}
        for s, e, what in edits:
            buf += data[p:s]
            if isinstance(what, bytes):
                buf += what
            else:
                self.pieces.append(bytes(buf))
                buf = bytearray()
                if what[0] == "txn":
                    _t, prefix, width, quoted = what
                    pad = width - len(prefix) if width else 0
                    self.slots.append((f"{prefix}{pat.OPEN}n{k}.{max(pad, 0)}{pat.CLOSE}", width, quoted))
                    k += 1
                elif what[4] is not None:
                    _t, pattern, row, quoted, own = what
                    has_n, has_p = pat.n_roles(pattern)
                    self.slots.append((pat.to_marked(pattern, rk.get(own, 0), row, rule=own), None, quoted))
                    rk[own] = rk.get(own, 0) + (has_n or has_p)
                else:
                    _t, pattern, row, quoted, _own = what
                    self.slots.append((pat.to_marked(pattern, k, row, kp=kp), None, quoted))
                    has_n, has_p = pat.n_roles(pattern)
                    k += has_n
                    kp += has_p
            p = e
        buf += data[p:]
        self.end = bytes(buf)
        self.count, self.p_count, self.rule_counts = k, kp, rk

    def _value(self, slot, txn_start, file_no, index):
        marked, width, quoted = slot
        text = pat.render(marked, txn_start, file_no, index)
        if width is not None and len(text) > width:
            raise CsvError(f"TxnID {text} doesn't fit in {width} characters.")
        raw = text.encode(self.enc, "replace")
        if quoted or any(ch in raw for ch in (self.delim, b'"', b"\n", b"\r")):
            raw = b'"' + raw.replace(b'"', b'""') + b'"'
        return raw

    def first_id(self, n):
        return pat.render(self.slots[0][0], n, 1, 1) if self.slots else None

    def build(self, txn_start, file_no=None, index=None):
        out = []
        for k, slot in enumerate(self.slots):
            out += (self.pieces[k], self._value(slot, txn_start, file_no, index))
        out.append(self.end)
        return b"".join(out)


def rule_slots(data, rules):
    """{rule: numbers it uses in this file} for rules with their own Start/End numbers."""
    recs = parse(data, detect_delimiter(data))
    out = {}
    for ri, r in enumerate(rules):
        if not r.get("range") or not any(pat.n_roles(str(r.get("value") or ""))):
            continue
        rf, rt, col = int(r["line_from"]), int(r["line_to"]), int(r["col_from"])
        out[ri] = sum(1 for i in range(rf - 1, min(rt, len(recs))) if len(recs[i]) >= col)
    return out


def count_slots(data, rules, prefix=False):
    """Numbers one file takes from the suffix tracker (prefix=True: from the prefix tracker)."""
    recs = parse(data, detect_delimiter(data))
    n = 0
    for r in rules:
        if r.get("range"):
            continue
        if r.get("type") == PATTERN:
            if not pat.n_roles(str(r.get("value") or ""))[1 if prefix else 0]:
                continue
        elif r.get("type") != TXN or prefix:
            continue
        rf, rt, col = int(r["line_from"]), int(r["line_to"]), int(r["col_from"])
        n += sum(1 for ri in range(rf - 1, min(rt, len(recs))) if len(recs[ri]) >= col)
    return n

"""
txt_support.py - Fixed-width text files for the Bulk File Generator.

The person selects column ranges on the template (like Notepad++: line, column, selection)
and says what goes there for a range of lines: a unique TxnID (prefix + tracker number,
zero-padded to the selection's width), fixed text (padded with spaces), or a date. Every
other character, every line ending and every line length stays as in the template.
Columns count characters, one per byte (a tab is one character).
"""
import datetime
import re

import patterns as pat

TXN, TEXT, DATE, PATTERN = "txn", "text", "date", "pattern"

DATE_FORMATS = {
    "dd/mm/yyyy": "%d/%m/%Y", "dd-mm-yyyy": "%d-%m-%Y", "dd.mm.yyyy": "%d.%m.%Y",
    "mm/dd/yyyy": "%m/%d/%Y", "yyyy-mm-dd": "%Y-%m-%d", "yyyy/mm/dd": "%Y/%m/%d",
    "ddmmyyyy": "%d%m%Y", "yyyymmdd": "%Y%m%d", "dd/mm/yy": "%d/%m/%y", "ddmmyy": "%d%m%y",
    "yymmdd": "%y%m%d",
}


class TxtError(Exception):
    pass


def split_lines(data):
    """[(content, line ending)] for every line, bytes kept exactly."""
    out = []
    for raw in data.splitlines(keepends=True):
        body = raw.rstrip(b"\r\n")
        out.append((body, raw[len(body):]))
    return out


def read_text(path):
    with open(path, "rb") as f:
        data = f.read()
    if b"\0" in data[:65536]:
        raise TxtError("This doesn't look like a text file.")
    return data


def view(data, start=1, count=200):
    lines = split_lines(data)
    a = max(1, start)
    return {
        "lines": [b.decode("latin-1") for b, _e in lines[a - 1:a - 1 + count]],
        "start": a, "line_count": len(lines),
        "lengths": [len(b) for b, _e in lines], "size": len(data),
    }


def format_date(iso, fmt):
    if fmt not in DATE_FORMATS:
        raise TxtError(f"Unknown date format {fmt}.")
    return datetime.date.fromisoformat(iso).strftime(DATE_FORMATS[fmt])


def text_encoding(data, rules):
    """Netpay: latin-1 as always. Your own projects: UTF-8 when the template is UTF-8 or plain
    ASCII (so any language or symbol can be written), else the Windows code page of the file."""
    if not any(r.get("free") for r in rules):
        return "latin-1"
    try:
        data.decode("utf-8")
        return "utf-8"
    except UnicodeDecodeError:
        return "cp1252"


def encode_text(text, enc):
    try:
        return text.encode(enc)
    except UnicodeEncodeError:
        return b"".join(c.encode(enc, "replace") if c.encode(enc, "ignore") else b"?" for c in text)


def like_of(rule):
    """'Only lines like the selected one': the text before and after the selection on that line,
    as the bytes the page saw (it shows lines as Latin-1)."""
    like = rule.get("like")
    if not rule.get("free") or not isinstance(like, dict):
        return None
    try:
        return str(like.get("before") or "").encode("latin-1"), str(like.get("after") or "").encode("latin-1")
    except UnicodeEncodeError:
        return None


def span(body, rule, cf, ct, like=None):
    """Where a rule writes on one line, or None when the line isn't one it changes."""
    if like is not None:
        before, after = like
        if len(body) >= len(before) + len(after) and body.startswith(before) and body.endswith(after):
            return len(before), len(body) - len(after)
        return None
    return (cf - 1, ct) if len(body) >= ct else None


def xml_text(text):
    return str(text).replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def keeps_width(rule):
    """Netpay selections always keep the template's width; in your own projects only when
    'Keep this part's width' is ticked."""
    return not rule.get("free") or (bool(rule.get("keep_width")) and like_of(rule) is None)


def _int(rule, key):
    try:
        return int(rule.get(key))
    except (TypeError, ValueError):
        return None


def validate_rules(rules, txn_next=None):
    errors = []
    if not rules:
        return ["Select at least one part of the template to change."]
    spans = []
    for i, r in enumerate(rules, start=1):
        tag = f"Selection {i}"
        lf, lt, cf, ct = (_int(r, k) for k in ("line_from", "line_to", "col_from", "col_to"))
        if None in (lf, lt, cf, ct) or min(lf, lt, cf, ct) < 1:
            errors.append(f"{tag}: lines and columns must be whole numbers from 1.")
            continue
        if lf > lt:
            errors.append(f"{tag}: the first line is after the last line.")
        if cf > ct:
            errors.append(f"{tag}: the first column is after the last column.")
            continue
        width = ct - cf + 1
        kind = r.get("type")
        fixed = keeps_width(r)
        if kind == TXN:
            prefix = str(r.get("prefix") or "")
            if any(c in prefix for c in "\r\n"):
                errors.append(f"{tag}: the prefix can't contain line breaks.")
            if txn_next is not None and fixed:
                digits = len(str(txn_next))
                room = width - digits
                if room < 0:
                    errors.append(f"{tag}: the selection is {width} characters but the tracker number "
                                  f"{txn_next} has {digits} digits, so it doesn't fit.")
                elif len(prefix) > room:
                    errors.append(f"{tag}: the prefix can be at most {room} characters "
                                  f"({width} selected - {digits} tracker digits).")
        elif kind == PATTERN:
            if not r.get("free"):
                errors.append(f"{tag}: patterns are available in your own projects (Create a project).")
            else:
                err = pat.validate(str(r.get("value") or ""))
                if err:
                    errors.append(f"{tag}: pattern: {err}")
        elif kind == TEXT:
            value = str(r.get("value") or "")
            if any(c in value for c in "\r\n"):
                errors.append(f"{tag}: the text can't contain line breaks.")
            if fixed and len(value) > width:
                errors.append(f"{tag}: the text is {len(value)} characters but the selection is {width}.")
        elif kind == DATE:
            try:
                text = format_date(str(r.get("date") or ""), str(r.get("format") or ""))
                if fixed and len(text) != width:
                    errors.append(f"{tag}: the date format {r.get('format')} is {len(text)} characters "
                                  f"but the selection is {width}.")
            except (TxtError, ValueError):
                errors.append(f"{tag}: pick a date and a date format.")
        else:
            errors.append(f"{tag}: choose TxnID, text or date.")
        spans.append((i, lf, lt, cf, ct, like_of(r)))
    for a in range(len(spans)):
        for b in range(a + 1, len(spans)):
            i, lf, lt, cf, ct, la = spans[a]
            j, lf2, lt2, cf2, ct2, lb = spans[b]
            if not (lf <= lt2 and lf2 <= lt):
                continue
            if la is not None and lb is not None:
                # matched by the text around them: only lines both could match can clash
                same_start = la[0].startswith(lb[0]) or lb[0].startswith(la[0])
                same_end = la[1].endswith(lb[1]) or lb[1].endswith(la[1])
                if same_start and same_end:
                    errors.append(f"Selections {i} and {j} change the same lines.")
            elif la is None and lb is None and cf <= ct2 and cf2 <= ct:
                errors.append(f"Selections {i} and {j} overlap.")
    return errors


class Plan:
    """The template cut into fixed pieces around the TxnID slots. Text and dates are written
    once; a part that doesn't keep its width can make its line longer or shorter."""

    def __init__(self, data, rules):
        lines = split_lines(data)
        self.size = len(data)
        self.enc = text_encoding(data, rules)
        xml = data.lstrip()[:1] == b"<"
        edits = {}                  # line index -> [(col0, col1, bytes | (prefix, width or None))]
        self.skipped = 0
        for ri, r in enumerate(rules):
            lf, lt, cf, ct = (int(r[k]) for k in ("line_from", "line_to", "col_from", "col_to"))
            width = ct - cf + 1
            fixed = keeps_width(r)
            like = like_of(r)
            esc = xml and like is not None
            own = ri if r.get("range") else None
            if r["type"] == TEXT:
                text = str(r.get("value") or "")
                text = xml_text(text) if esc else text
                value = encode_text(text.ljust(width) if fixed else text, self.enc)
            elif r["type"] == DATE:
                value = format_date(r["date"], r["format"]).encode("ascii")
            elif r["type"] == PATTERN:
                value = ("pat", str(r.get("value") or ""), width if fixed else None, own, esc)
            else:
                value = ("txn", str(r.get("prefix") or ""), width if fixed else None, None, esc)
            for li in range(lf - 1, min(lt, len(lines))):
                at = span(lines[li][0], r, cf, ct, like)
                if at is None:
                    if like is None:
                        self.skipped += 1
                    continue
                edits.setdefault(li, []).append((at[0], at[1], value))
        self.pieces, self.slots = [], []      # slot: (text with per-file markers, width or None, is_pattern)
        buf, k, kp, rk = bytearray(), 0, 0, {}
        for li, (body, end) in enumerate(lines):
            p = 0
            for c0, c1, value in sorted(edits.get(li, []), key=lambda e: e[0]):
                if c0 < p:
                    raise TxtError(f"Two selections change the same characters on line {li + 1}. Make them not overlap.")
                buf += body[p:c0]
                if isinstance(value, bytes):
                    buf += value
                else:
                    self.pieces.append(bytes(buf))
                    buf = bytearray()
                    kind, text, width, own, esc = value
                    if own is not None:
                        has_n, has_p = pat.n_roles(text)
                        self.slots.append((pat.to_marked(text, rk.get(own, 0), li + 1, rule=own), width, True, esc))
                        rk[own] = rk.get(own, 0) + (has_n or has_p)
                    elif kind == "txn":
                        pad = width - len(text) if width else 0
                        self.slots.append((f"{text}{pat.OPEN}n{k}.{max(pad, 0)}{pat.CLOSE}", width, False, esc))
                        k += 1
                    else:
                        self.slots.append((pat.to_marked(text, k, li + 1, kp=kp), width, True, esc))
                        has_n, has_p = pat.n_roles(text)
                        k += has_n
                        kp += has_p
                p = c1
            buf += body[p:] + end
        self.end = bytes(buf)
        self.count, self.p_count, self.rule_counts = k, kp, rk

    @staticmethod
    def _value(slot, txn_start, file_no, index):
        marked, width, is_pattern, esc = slot
        text = pat.render(marked, txn_start, file_no, index)
        if esc:
            text = xml_text(text)
        if width is not None:
            if len(text) > width:
                raise TxtError(f"{'Value' if is_pattern else 'TxnID'} {text} doesn't fit in {width} characters.")
            text = text.ljust(width)
        return text

    def first_id(self, n):
        return self._value(self.slots[0], n, 1, 1) if self.slots else None

    def build(self, txn_start, file_no=None, index=None):
        if getattr(self, "_fast", None) is None:
            self._fast = [None if slot[3] else pat.simple(slot[0]) for slot in self.slots]
        starts, n_start, p_start = pat.split_starts(txn_start)
        out = []
        add, pieces, enc, fast = out.append, self.pieces, self.enc, self._fast
        for k, slot in enumerate(self.slots):
            add(pieces[k])
            f = fast[k]
            num = pat.fill_simple(f[1], starts, n_start, p_start) if f is not None else None
            if num is None:
                add(encode_text(self._value(slot, txn_start, file_no, index), enc))
                continue
            text = f[0] + num + f[2]
            width = slot[1]
            if width is not None:
                if len(text) > width:
                    raise TxtError(f"{'Value' if slot[2] else 'TxnID'} {text} doesn't fit in {width} characters.")
                text = text.ljust(width)
            add(encode_text(text, enc))
        add(self.end)
        return b"".join(out)


def rule_slots(data, rules):
    """{rule: numbers it uses in this file} for rules with their own Start/End numbers."""
    lines = split_lines(data)
    out = {}
    for ri, r in enumerate(rules):
        if not r.get("range") or not any(pat.n_roles(str(r.get("value") or ""))):
            continue
        lf, lt, cf, ct = int(r["line_from"]), int(r["line_to"]), int(r["col_from"]), int(r["col_to"])
        like = like_of(r)
        out[ri] = sum(1 for li in range(lf - 1, min(lt, len(lines))) if span(lines[li][0], r, cf, ct, like) is not None)
    return out


def count_slots(data, rules, prefix=False):
    """Numbers one file takes from the suffix tracker (prefix=True: from the prefix tracker)."""
    lines = split_lines(data)
    n = 0
    for r in rules:
        if r.get("range"):
            continue
        if r.get("type") == PATTERN:
            if not pat.n_roles(str(r.get("value") or ""))[1 if prefix else 0]:
                continue
        elif r.get("type") != TXN or prefix:
            continue
        lf, lt, cf, ct = int(r["line_from"]), int(r["line_to"]), int(r["col_from"]), int(r["col_to"])
        like = like_of(r)
        n += sum(1 for li in range(lf - 1, min(lt, len(lines))) if span(lines[li][0], r, cf, ct, like) is not None)
    return n

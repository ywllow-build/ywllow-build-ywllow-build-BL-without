"""
patterns.py - Value and file-name patterns for your own projects.

    {n}            a unique number from the project's suffix tracker, new for every cell ({n:8} pads to 8 digits)
    {p}            the same from the project's prefix tracker ({p:8} pads to 8 digits)
    {file}         the file's number, the same everywhere in that file ({file:6} pads to 6 digits)
    {i}            the file's position in this batch: 1, 2, 3 ...
    {row}          the row (or line) number the value is written to
    {date}         today's date as dd/mm/yyyy ({date:yyyymmdd}, {date:dd-mm-yy} ... for other formats)
    {{  }}         a literal { or }

Engines carry per-file values as text with markers: OPEN + token + CLOSE, where token is
    "<k>"            legacy Netpay TxnID: the number txn_start - k
    "n<k>.<pad>"     {n}: txn_start - k, zero-padded to pad digits (0 = no padding)
    "p<k>.<pad>"     {p}: prefix_start - k
    "r<rule>_<k>.<pad>"  {n} of a rule with its own Start/End numbers: the rule's number for this
                     file + k * step (step +1 counting up, -1 counting down)
    "f<pad>"         {file}
    "i<pad>"         {i}
"""
import datetime
import functools
import bisect
import re

OPEN, CLOSE = "", ""
MARK_RE = re.compile(OPEN + r"(\d+|[np]\d+\.\d+|r\d+_\d+\.\d+|f\d+|i\d+)" + CLOSE)


class Starts:
    """Where the numbers of one file begin: the suffix and prefix trackers (n, p) and, for rules
    with their own Start/End numbers, ranges = {rule: (number for this file's first cell, step)}."""
    __slots__ = ("n", "p", "ranges")

    def __init__(self, n=None, p=None, ranges=None):
        self.n, self.p, self.ranges = n, p, ranges or {}


def range_step(start, end):
    return 1 if int(end) >= int(start) else -1


def range_size(start, end):
    return abs(int(end) - int(start)) + 1


class FreeRange:
    """The numbers from start towards end, leaving out the ones already used ("use only free
    numbers"). at(q) is the q-th free number (q = 0 for the first)."""

    def __init__(self, start, end, used):
        self.start, self.end = int(start), int(end)
        self.step = range_step(start, end)
        lo, hi = min(self.start, self.end), max(self.start, self.end)
        spans = sorted((max(lo, min(int(a), int(b))), min(hi, max(int(a), int(b))))
                       for a, b in used or [] if min(int(a), int(b)) <= hi and max(int(a), int(b)) >= lo)
        merged = []
        for a, b in spans:
            if merged and a <= merged[-1][1] + 1:
                merged[-1][1] = max(merged[-1][1], b)
            else:
                merged.append([a, b])
        free, cur = [], lo
        for a, b in merged:
            if a > cur:
                free.append((cur, a - 1))
            cur = max(cur, b + 1)
        if cur <= hi:
            free.append((cur, hi))
        if self.step < 0:
            free = [(b, a) for a, b in reversed(free)]
        self.free = free                     # in the order the numbers are handed out
        self.counts = []
        total = 0
        for a, b in free:
            total += abs(b - a) + 1
            self.counts.append(total)
        self.free_count = total

    def at(self, q):
        i = bisect.bisect_right(self.counts, q)
        if i >= len(self.free):
            raise IndexError("not enough free numbers")
        before = self.counts[i - 1] if i else 0
        return self.free[i][0] + (q - before) * self.step

    def spans(self, q0, count):
        """[[first, last], ...] of the numbers at positions q0 .. q0 + count - 1."""
        out, q, left = [], q0, count
        while left > 0:
            i = bisect.bisect_right(self.counts, q)
            if i >= len(self.free):
                break
            before = self.counts[i - 1] if i else 0
            a = self.free[i][0] + (q - before) * self.step
            take = min(left, self.counts[i] - q)
            out.append([a, a + (take - 1) * self.step])
            q += take
            left -= take
        return out


class FreeFrom:
    """A file's first position in a FreeRange: num(k) is its k-th number."""
    __slots__ = ("fr", "q0")

    def __init__(self, fr, q0):
        self.fr, self.q0 = fr, q0

    def num(self, k):
        return self.fr.at(self.q0 + k)


def range_num(r, k):
    """The k-th number of a file for a rule with its own Start/End: r is (first, step) or FreeFrom."""
    if type(r) is tuple:
        return r[0] + k * r[1]
    return r.num(k)
_PLACE_RE = re.compile(r"\{\{|\}\}|\{([^{}]*)\}|[{}]")
NAMES = ("n", "p", "file", "i", "row", "date")


class PatternError(Exception):
    pass


def parse(pattern):
    """[("lit", text) | ("n"|"file"|"i"|"row", pad) | ("date", format)]; raises PatternError."""
    parts, pos = [], 0
    text = str(pattern)
    for m in _PLACE_RE.finditer(text):
        if m.start() > pos:
            parts.append(("lit", text[pos:m.start()]))
        tok = m.group(0)
        if tok == "{{":
            parts.append(("lit", "{"))
        elif tok == "}}":
            parts.append(("lit", "}"))
        elif tok in ("{", "}"):
            raise PatternError(f"A single {tok} must be written as {tok}{tok} (or use a placeholder like {{n}}).")
        else:
            inner = m.group(1).strip()
            name, _, arg = inner.partition(":")
            name = name.strip().lower()
            if name not in NAMES:
                raise PatternError(f"{{{inner}}} isn't a placeholder. Use {{n}}, {{p}}, {{file}}, {{i}}, {{row}} or {{date}}.")
            if name == "date":
                fmt = arg.strip() or "dd/mm/yyyy"
                if not re.search(r"dd|mm|yy", fmt.lower()):
                    raise PatternError(f"{{date:{arg}}}: use dd, mm and yyyy (or yy), e.g. {{date:yyyymmdd}}.")
                parts.append(("date", fmt))
            else:
                pad = 0
                if arg.strip():
                    if not arg.strip().isdigit() or not 1 <= int(arg) <= 30:
                        raise PatternError(f"{{{inner}}}: the number after : is the digits to pad to (1-30).")
                    pad = int(arg)
                parts.append((name, pad))
        pos = m.end()
    if pos < len(text):
        parts.append(("lit", text[pos:]))
    return parts


def validate(pattern):
    try:
        parse(pattern)
        return None
    except PatternError as e:
        return str(e)


def uses(pattern, name):
    try:
        return any(p[0] == name for p in parse(pattern))
    except PatternError:
        return False


def n_roles(pattern):
    """(uses {n} - the suffix tracker, uses {p} - the prefix tracker)."""
    try:
        parts = parse(pattern)
    except PatternError:
        return False, False
    return any(x[0] == "n" for x in parts), any(x[0] == "p" for x in parts)


def literal(text):
    """Text that a pattern writes exactly as it is."""
    return str(text).replace("{", "{{").replace("}", "}}")


def start_at(n_start, p_start=None):
    """The per-file start handed to fill/render: an int, or (suffix start, prefix start)."""
    return n_start if p_start is None else (n_start, p_start)


def n_part(start):
    if isinstance(start, Starts):
        return start.n if start.n is not None else 0
    return start[0] if isinstance(start, tuple) else start


def format_date(fmt, day=None):
    day = day or datetime.date.today()
    out, i, low = [], 0, fmt.lower()
    while i < len(fmt):
        if low.startswith("yyyy", i):
            out.append(f"{day.year:04d}"); i += 4
        elif low.startswith("yy", i):
            out.append(f"{day.year % 100:02d}"); i += 2
        elif low.startswith("mm", i):
            out.append(f"{day.month:02d}"); i += 2
        elif low.startswith("dd", i):
            out.append(f"{day.day:02d}"); i += 2
        else:
            out.append(fmt[i]); i += 1
    return "".join(out)


def to_marked(pattern, k, row, escape=lambda s: s, kp=0, rule=None):
    """The pattern with {row} and {date} filled in and the per-file parts as markers.
    k / kp: this cell's offsets in the suffix / prefix trackers (used only if the pattern has them).
    rule: the rule's index when it has its own Start/End numbers; then {n} (and {p}) are its numbers
    and k is the cell's position among that rule's cells in the file."""
    out = []
    for kind, arg in parse(pattern):
        if rule is not None and kind in ("n", "p"):
            out.append(f"{OPEN}r{rule}_{k}.{arg}{CLOSE}")
        elif kind == "p":
            out.append(f"{OPEN}p{kp}.{arg}{CLOSE}")
        elif kind == "lit":
            out.append(escape(arg))
        elif kind == "row":
            out.append(str(row).zfill(arg))
        elif kind == "date":
            out.append(escape(format_date(arg)))
        elif kind == "n":
            out.append(f"{OPEN}n{k}.{arg}{CLOSE}")
        elif kind == "file":
            out.append(f"{OPEN}f{arg}{CLOSE}")
        else:
            out.append(f"{OPEN}i{arg}{CLOSE}")
    return "".join(out)


def fill(token, txn_start, file_no=None, index=None):
    """The text for one marker in one file."""
    if isinstance(txn_start, Starts):
        if token[0] == "r":
            head, pad = token[1:].split(".")
            rule, k = (int(x) for x in head.split("_"))
            return str(range_num(txn_start.ranges[rule], k)).zfill(int(pad))
        n_start, p_start = txn_start.n, txn_start.p
    else:
        n_start, p_start = txn_start if isinstance(txn_start, tuple) else (txn_start, None)
    if token.isdigit():
        return str(n_start - int(token))
    kind, rest = token[0], token[1:]
    if kind in "np":
        k, pad = rest.split(".")
        base = n_start if kind == "n" else p_start
        if base is None:
            raise PatternError("This project has no prefix tracker.")
        return str(base - int(k)).zfill(int(pad))
    value = file_no if kind == "f" else index
    return str(value if value is not None else 1).zfill(int(rest))


@functools.lru_cache(maxsize=1 << 18)
def _parts(marked):
    """A marked text split once into (text, marker, text, marker, ..., text)."""
    return tuple(MARK_RE.split(marked))


@functools.lru_cache(maxsize=1 << 18)
def _token(token):
    """One marker read once: what to fill in and how many digits."""
    if token.isdigit():
        return ("legacy", int(token), 0, 0)
    kind, rest = token[0], token[1:]
    if kind == "r":
        head, pad = rest.split(".")
        rule, k = (int(x) for x in head.split("_"))
        return ("r", rule, k, int(pad))
    if kind in "np":
        k, pad = rest.split(".")
        return (kind, int(k), int(pad), 0)
    return (kind, int(rest), 0, 0)


def _fill_fast(token, starts, n_start, p_start, file_no, index):
    kind, a, b, c = _token(token)
    if kind == "r":
        return str(range_num(starts.ranges[a], b)).zfill(c)
    if kind == "legacy":
        return str(n_start - a)
    if kind in "np":
        base = n_start if kind == "n" else p_start
        if base is None:
            raise PatternError("This project has no prefix tracker.")
        return str(base - a).zfill(b)
    value = file_no if kind == "f" else index
    return str(value if value is not None else 1).zfill(a)


def read_tokens(slots):
    """The markers of a part read once, for fill_many."""
    return [_token(t) for t in slots]


def fill_many(tokens, txn_start, file_no=None, index=None):
    """The text for every marker of one part in one file, from tokens read once by read_tokens.
    Gives exactly what fill() gives for each marker, much faster for many cells."""
    if isinstance(txn_start, Starts):
        ranges, n_start, p_start = txn_start.ranges, txn_start.n, txn_start.p
    else:
        ranges = None
        n_start, p_start = txn_start if isinstance(txn_start, tuple) else (txn_start, None)
    out = []
    add = out.append
    for kind, a, b, c in tokens:
        if kind == "r":
            add(str(range_num(ranges[a], b)).zfill(c))
        elif kind == "legacy":
            add(str(n_start - a))
        elif kind == "n":
            add(str(n_start - a).zfill(b))
        elif kind == "p":
            if p_start is None:
                raise PatternError("This project has no prefix tracker.")
            add(str(p_start - a).zfill(b))
        else:
            value = file_no if kind == "f" else index
            add(str(value if value is not None else 1).zfill(a))
    return out


def simple(marked):
    """(text before, marker, text after) when a marked text has exactly one number marker of
    the plain kinds (TxnID, {n}, {p}, own range); None otherwise. Lets callers fill many values
    quickly without the general path."""
    parts = _parts(marked)
    if len(parts) != 3:
        return None
    return parts[0], _token(parts[1]), parts[2]


def fill_simple(token, starts, n_start, p_start):
    kind, a, b, c = token
    if kind == "n":
        return str(n_start - a).zfill(b)
    if kind == "r":
        return str(range_num(starts.ranges[a], b)).zfill(c)
    if kind == "legacy":
        return str(n_start - a)
    if kind == "p":
        if p_start is None:
            raise PatternError("This project has no prefix tracker.")
        return str(p_start - a).zfill(b)
    return None


def split_starts(txn_start):
    """(Starts or None, n start, p start) for any form of txn_start."""
    if isinstance(txn_start, Starts):
        return txn_start, txn_start.n, txn_start.p
    n_start, p_start = txn_start if isinstance(txn_start, tuple) else (txn_start, None)
    return None, n_start, p_start


def render(marked, txn_start, file_no=None, index=None):
    parts = _parts(marked)
    if len(parts) == 1:
        return marked
    if isinstance(txn_start, Starts):
        starts, n_start, p_start = txn_start, txn_start.n, txn_start.p
    else:
        starts = None
        n_start, p_start = txn_start if isinstance(txn_start, tuple) else (txn_start, None)
    out = [parts[0]]
    for i in range(1, len(parts), 2):
        out.append(_fill_fast(parts[i], starts, n_start, p_start, file_no, index))
        out.append(parts[i + 1])
    return "".join(out)


def n_offsets(marked):
    """The TxnID offsets used by a marked text (legacy and {n} markers)."""
    out = set()
    for tok in MARK_RE.findall(marked):
        if tok.isdigit():
            out.add(int(tok))
        elif tok[0] == "n":
            out.add(int(tok[1:].split(".")[0]))
    return out


def r_offsets(marked):
    """(rule, offset) pairs of the own-range numbers used by a marked text."""
    out = set()
    for tok in MARK_RE.findall(marked):
        if tok[0] == "r":
            rule, k = tok[1:].split(".")[0].split("_")
            out.add((int(rule), int(k)))
    return out


def p_offsets(marked):
    """The prefix-tracker offsets used by a marked text."""
    return {int(tok[1:].split(".")[0]) for tok in MARK_RE.findall(marked) if tok[0] == "p"}


def file_name(pattern, file_no, index):
    """A file name from a pattern ({file}, {i}, {date}; {n}, {p} and {row} aren't used in names)."""
    out = []
    for kind, arg in parse(pattern):
        if kind == "lit":
            out.append(arg)
        elif kind == "date":
            out.append(format_date(arg))
        elif kind == "file":
            out.append(str(file_no).zfill(arg))
        elif kind == "i":
            out.append(str(index).zfill(arg))
        else:
            raise PatternError(f"{{{kind}}} can't be used in a file name; use {{file}} or {{i}}.")
    return "".join(out)

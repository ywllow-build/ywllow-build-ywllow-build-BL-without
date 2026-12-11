"""
xls_support.py - Excel 97-2003 (.xls) support for the Bulk File Generator.

An .xls file is a "compound file" (a small file system inside one file) holding a stream
called "Workbook", which is a list of binary records. This module changes only what it
must, the same way the .xlsx engine does:
  - text cells point into one shared text list (the SST record); TxnIDs and text dates are
    written into that list, and the cells keep their own formatting;
  - real Excel dates are written as number cells with a date format;
  - every other record, every other sheet and every other stream is copied unchanged;
  - the compound file keeps the template's layout, so files stay the template's size
    whenever the new text is not longer than the old.
Plain Python only (no extra libraries), so it works inside the .exe.
"""
import math
import re
import struct

import patterns as pat

# ---------------------------------------------------------------- errors
class XlsError(Exception):
    """A problem with the .xls file, worded for the person using the app."""


# =====================================================================
# COMPOUND FILE (the container)
# =====================================================================
CFB_SIGNATURE = b"\xD0\xCF\x11\xE0\xA1\xB1\x1A\xE1"
FREESECT, ENDOFCHAIN, FATSECT, DIFSECT = 0xFFFFFFFF, 0xFFFFFFFE, 0xFFFFFFFD, 0xFFFFFFFC
MAXREGSECT = 0xFFFFFFFA


def is_xls(data_or_path):
    if isinstance(data_or_path, (bytes, bytearray)):
        return bytes(data_or_path[:8]) == CFB_SIGNATURE
    with open(data_or_path, "rb") as f:
        return f.read(8) == CFB_SIGNATURE


class CompoundFile:
    """Reads a compound file kept in memory and finds the Workbook stream."""

    def __init__(self, data):
        if bytes(data[:8]) != CFB_SIGNATURE:
            if bytes(data[:2]) == b"PK":
                raise XlsError("This file is really an .xlsx file with an .xls name. "
                               "Rename it to .xlsx, or save it in Excel as 'Excel 97-2003 Workbook (*.xls)'.")
            raise XlsError("This isn't a valid .xls file (it may be damaged, or a different file type).")
        self.data = data
        h = data[:512]
        self.major = struct.unpack_from("<H", h, 0x1A)[0]
        self.ss = 1 << struct.unpack_from("<H", h, 0x1E)[0]
        self.mss = 1 << struct.unpack_from("<H", h, 0x20)[0]
        (self.n_dir_sectors, self.n_fat, self.dir_start, _txn, self.mini_cutoff,
         self.minifat_start, self.n_minifat, self.difat_start, self.n_difat) = \
            struct.unpack_from("<IIIIIIIII", h, 0x28)
        if self.ss not in (512, 4096):
            raise XlsError("This .xls file uses an unsupported layout.")
        self.header_size = 512 if self.ss == 512 else 4096
        # where each FAT sector lives (header slots first, then the DIFAT chain)
        self.fat_sectors = [x for x in struct.unpack_from("<109I", h, 0x4C)][:min(self.n_fat, 109)]
        self.difat_sectors = []
        d = self.difat_start
        per = self.ss // 4 - 1
        while len(self.fat_sectors) < self.n_fat and d not in (ENDOFCHAIN, FREESECT) and len(self.difat_sectors) <= self.n_difat:
            self.difat_sectors.append(d)
            vals = struct.unpack_from(f"<{per + 1}I", data, self.offset(d))
            self.fat_sectors.extend(vals[:per])
            d = vals[per]
        self.fat_sectors = self.fat_sectors[:self.n_fat]
        per_fat = self.ss // 4
        fat = []
        for s in self.fat_sectors:
            fat.extend(struct.unpack_from(f"<{per_fat}I", data, self.offset(s)))
        self.fat = fat
        # directory
        self.dir_chain = self.chain(self.dir_start)
        self.entries = []
        for s in self.dir_chain:
            off = self.offset(s)
            for i in range(self.ss // 128):
                self.entries.append(off + i * 128)
        # small streams live in the mini stream (64-byte sectors inside the root entry's stream)
        self.minifat_sectors = self.chain(self.minifat_start) if self.n_minifat and self.minifat_start <= MAXREGSECT else []
        self.minifat = []
        for s in self.minifat_sectors:
            self.minifat.extend(struct.unpack_from(f"<{self.ss // 4}I", data, self.offset(s)))
        self._ministream = None

    def ministream(self):
        if self._ministream is None:
            _n, _t, start, size, _o = self.entry(0)
            self._ministream = b"".join(bytes(self.data[self.offset(s):self.offset(s) + self.ss])
                                        for s in self.chain(start))[:size] if start <= MAXREGSECT else b""
        return self._ministream

    def mini_chain(self, start):
        out, s, guard = [], start, len(self.minifat) + 1
        while s <= MAXREGSECT:
            if s >= len(self.minifat) or len(out) > guard:
                raise XlsError("This .xls file is damaged (broken sector chain).")
            out.append(s)
            s = self.minifat[s]
        return out

    def offset(self, sector):
        return self.header_size + sector * self.ss

    def chain(self, start):
        out, s, guard = [], start, len(self.fat) + 1
        while s <= MAXREGSECT:
            if s >= len(self.fat) or len(out) > guard:
                raise XlsError("This .xls file is damaged (broken sector chain).")
            out.append(s)
            s = self.fat[s]
        return out

    def entry(self, i):
        off = self.entries[i]
        e = self.data[off:off + 128]
        nlen = struct.unpack_from("<H", e, 64)[0]
        name = e[:max(0, nlen - 2)].decode("utf-16-le", "replace")
        etype = e[66]
        start = struct.unpack_from("<I", e, 116)[0]
        size = struct.unpack_from("<Q", e, 120)[0]
        if self.major == 3:
            size &= 0xFFFFFFFF
        return name, etype, start, size, off

    def find_stream(self, *names):
        wanted = {n.lower() for n in names}
        for i in range(len(self.entries)):
            name, etype, start, size, off = self.entry(i)
            if etype == 2 and name.lower() in wanted:
                return i
        return None

    def workbook_index(self):
        i = self.find_stream("Workbook")
        if i is None:
            if self.find_stream("Book") is not None:
                raise XlsError("This .xls file is in a very old Excel format (Excel 95 or earlier). "
                               "Open it in Excel and save it as 'Excel 97-2003 Workbook (*.xls)'.")
            if self.find_stream("EncryptedPackage") is not None:
                raise XlsError("This file is password-protected. Remove the password in Excel and try again.")
            raise XlsError("This .xls file has no workbook inside it.")
        return i

    def read_stream(self, i):
        name, etype, start, size, off = self.entry(i)
        if size < self.mini_cutoff:
            ms, m = self.ministream(), self.mss
            mchain = self.mini_chain(start)
            return b"".join(ms[s * m:(s + 1) * m] for s in mchain)[:size], []
        chain = self.chain(start)
        ss, d = self.ss, self.data
        parts = []
        # join runs of consecutive sectors for speed
        j = 0
        while j < len(chain):
            k = j
            while k + 1 < len(chain) and chain[k + 1] == chain[k] + 1:
                k += 1
            a = self.offset(chain[j])
            parts.append(d[a:a + (k - j + 1) * ss])
            j = k + 1
        return b"".join(parts)[:size], chain


class StreamWriter:
    """Writes a new Workbook stream into a copy of the template's compound file.
    The stream reuses its own sectors; sectors it no longer needs are emptied and marked
    free (so the file keeps the template's size), and extra sectors are added only if the
    new stream is longer than the old one could hold."""

    def __init__(self, cf, index):
        self.cf = cf
        self.index = index
        _name, _t, start, self.old_size, self.entry_off = cf.entry(index)
        self.small = self.old_size < cf.mini_cutoff
        self.chain = [] if self.small else cf.chain(start)
        self.mini = cf.mini_chain(start) if self.small else []
        self.free = sorted(s for s in range(min(len(cf.fat), (len(cf.data) - cf.header_size) // cf.ss))
                           if cf.fat[s] == FREESECT)

    def build(self, stream):
        cf = self.cf
        ss = cf.ss
        if len(stream) < cf.mini_cutoff:                 # must stay a "big" stream
            stream = stream + b"\0" * (cf.mini_cutoff - len(stream))
        need = -(-len(stream) // ss)
        out = bytearray(cf.data)
        fat = list(cf.fat)
        fat_sectors = list(cf.fat_sectors)
        difat_sectors = list(cf.difat_sectors)
        chain = self.chain[:need]
        n_file_sectors = (len(out) - cf.header_size) // ss

        def grow_fat(min_len):
            nonlocal n_file_sectors
            while len(fat) < min_len:
                # a new FAT sector at the end of the file
                new = n_file_sectors
                n_file_sectors += 1
                out.extend(b"\xFF" * ss)
                fat.extend([FREESECT] * (ss // 4))
                fat_sectors.append(new)
                fat[new] = FATSECT
                if len(fat_sectors) > 109:
                    per = ss // 4 - 1
                    slot = len(fat_sectors) - 109 - 1
                    if slot // per >= len(difat_sectors):
                        d = n_file_sectors
                        n_file_sectors += 1
                        out.extend(b"\xFF" * ss)
                        if len(fat) <= d:
                            fat.extend([FREESECT] * (ss // 4))
                        fat[d] = DIFSECT
                        difat_sectors.append(d)

        if need > len(chain):
            pool = [s for s in self.free if s not in chain]
            while len(chain) < need and pool:
                chain.append(pool.pop(0))
            while len(chain) < need:
                s = n_file_sectors
                n_file_sectors += 1
                out.extend(b"\0" * ss)
                grow_fat(s + 1)
                chain.append(s)
        # write the stream into its sectors
        for j, s in enumerate(chain):
            piece = stream[j * ss:(j + 1) * ss]
            a = cf.offset(s)
            out[a:a + ss] = piece + b"\0" * (ss - len(piece))
        # sectors the stream no longer uses: empty and free
        for s in self.chain[need:]:
            a = cf.offset(s)
            out[a:a + ss] = b"\0" * ss
            fat[s] = FREESECT
        for j, s in enumerate(chain):
            fat[s] = chain[j + 1] if j + 1 < len(chain) else ENDOFCHAIN
        # FAT back into its sectors
        per_fat = ss // 4
        for k, s in enumerate(fat_sectors):
            vals = fat[k * per_fat:(k + 1) * per_fat]
            vals = vals + [FREESECT] * (per_fat - len(vals))
            struct.pack_into(f"<{per_fat}I", out, cf.offset(s), *vals)
        # DIFAT (header slots, then DIFAT sectors)
        head = fat_sectors[:109] + [FREESECT] * (109 - min(109, len(fat_sectors)))
        struct.pack_into("<109I", out, 0x4C, *head)
        per = ss // 4 - 1
        rest = fat_sectors[109:]
        for k, d in enumerate(difat_sectors):
            vals = rest[k * per:(k + 1) * per]
            vals = vals + [FREESECT] * (per - len(vals))
            nxt = difat_sectors[k + 1] if k + 1 < len(difat_sectors) else ENDOFCHAIN
            struct.pack_into(f"<{per + 1}I", out, cf.offset(d), *(vals + [nxt]))
        if self.mini:                                    # the old copy in the mini stream is freed
            minifat = list(cf.minifat)
            for s in self.mini:
                minifat[s] = FREESECT
            for k, s in enumerate(cf.minifat_sectors):
                vals = minifat[k * per_fat:(k + 1) * per_fat]
                struct.pack_into(f"<{per_fat}I", out, cf.offset(s), *(vals + [FREESECT] * (per_fat - len(vals))))
        struct.pack_into("<I", out, 0x2C, len(fat_sectors))
        struct.pack_into("<I", out, 0x44, difat_sectors[0] if difat_sectors else ENDOFCHAIN)
        struct.pack_into("<I", out, 0x48, len(difat_sectors))
        # directory entry: new start and size
        struct.pack_into("<I", out, self.entry_off + 116, chain[0])
        if cf.major == 3:
            struct.pack_into("<I", out, self.entry_off + 120, len(stream))
        else:
            struct.pack_into("<Q", out, self.entry_off + 120, len(stream))
        return out


# =====================================================================
# BIFF8 RECORDS
# =====================================================================
BOF, EOF_, CONTINUE = 0x0809, 0x000A, 0x003C
SST, EXTSST, BOUNDSHEET, XF, FORMAT, WINDOW1, DATEMODE, FILEPASS = \
    0x00FC, 0x00FF, 0x0085, 0x00E0, 0x041E, 0x003D, 0x0022, 0x002F
INDEX, DBCELL, ROW, DIMENSIONS, DEFCOLWIDTH, COLINFO = 0x020B, 0x00D7, 0x0208, 0x0200, 0x0055, 0x007D
BLANK, NUMBER, LABEL, BOOLERR, FORMULA, STRING, RK, MULRK, MULBLANK, LABELSST, RSTRING = \
    0x0201, 0x0203, 0x0204, 0x0205, 0x0006, 0x0207, 0x027E, 0x00BD, 0x00BE, 0x00FD, 0x00D6
ARRAY, SHRFMLA, TABLE = 0x0221, 0x04BC, 0x0236
CELL_TYPES = {BLANK, NUMBER, LABEL, BOOLERR, FORMULA, RK, MULRK, MULBLANK, LABELSST, RSTRING}
FORMULA_FOLLOWERS = {STRING, ARRAY, SHRFMLA, TABLE}
MAX_RECORD_DATA = 8224
XLS_MAX_ROWS, XLS_MAX_COLS = 65536, 256


def iter_records(stream, start=0, end=None):
    """Yields (pos, type, data) for each record from start up to end."""
    end = len(stream) if end is None else end
    p = start
    unpack = struct.unpack_from
    while p + 4 <= end:
        rt, ln = unpack("<HH", stream, p)
        yield p, rt, stream[p + 4:p + 4 + ln]
        p += 4 + ln


def rec(rt, data):
    return struct.pack("<HH", rt, len(data)) + data


def substream_end(stream, start):
    """Position just after the EOF that closes the substream starting at start (a BOF)."""
    depth = 0
    for pos, rt, data in iter_records(stream, start):
        if rt == BOF:
            depth += 1
        elif rt == EOF_:
            depth -= 1
            if depth == 0:
                return pos + 4 + len(data)
    raise XlsError("This .xls file is damaged (a sheet has no end).")


# ---------------------------------------------------------------- shared text list (SST)
class SstString:
    """One entry of the shared text list, kept exactly as stored."""
    __slots__ = ("text", "high", "runs", "ext")

    def __init__(self, text, high=None, runs=b"", ext=b""):
        self.text = text
        self.high = high if high is not None else any(ord(ch) > 255 for ch in text)
        self.runs = runs        # rich-text formatting runs, raw (4 bytes each)
        self.ext = ext          # phonetic data, raw


def parse_sst(pieces):
    """pieces: data of the SST record and its CONTINUE records, in order.
    Returns (total_refs, [SstString]). Follows the rule that text can carry on in the
    next record, which then starts with a byte saying how the rest is stored."""
    total, unique = struct.unpack_from("<II", pieces[0], 0)
    out = []
    pi, p = 0, 8
    cur = pieces[0]

    def need(n):
        nonlocal pi, p, cur
        if p + n <= len(cur):
            return
        if p == len(cur) and pi + 1 < len(pieces):
            pi += 1
            cur, p = pieces[pi], 0
            return
        raise XlsError("This .xls file's text list is damaged.")

    def take(n):
        """n raw bytes that may run over into the next record (no flag byte)."""
        nonlocal pi, p, cur
        buf = bytearray()
        while n:
            if p >= len(cur):
                pi += 1
                if pi >= len(pieces):
                    raise XlsError("This .xls file's text list is damaged.")
                cur, p = pieces[pi], 0
            k = min(n, len(cur) - p)
            buf += cur[p:p + k]
            p += k
            n -= k
        return bytes(buf)

    for _ in range(unique):
        need(3)
        cch, flags = struct.unpack_from("<HB", cur, p)
        p += 3
        crun = cbext = 0
        if flags & 0x08:
            need(2)
            crun = struct.unpack_from("<H", cur, p)[0]
            p += 2
        if flags & 0x04:
            need(4)
            cbext = struct.unpack_from("<I", cur, p)[0]
            p += 4
        high = bool(flags & 0x01)
        chars = []
        left = cch
        first_high = high
        while left:
            if p >= len(cur):                          # carries on: new flag byte
                pi += 1
                if pi >= len(pieces):
                    raise XlsError("This .xls file's text list is damaged.")
                cur, p = pieces[pi], 1
                high = bool(cur[0] & 0x01)
            size = 2 if high else 1
            k = min(left, (len(cur) - p) // size)
            seg = cur[p:p + k * size]
            chars.append(seg.decode("utf-16-le") if high else seg.decode("latin-1"))
            p += k * size
            left -= k
        runs = take(4 * crun) if crun else b""
        ext = take(cbext) if cbext else b""
        s = SstString("".join(chars), first_high, runs, ext)
        out.append(s)
    return total, out


def build_sst(total, strings, sst_pos, dsst=None):
    """The SST record (+ CONTINUE records) and the EXTSST record for a list of strings.
    sst_pos: where the SST record starts in the Workbook stream (EXTSST stores positions).
    Returns (sst_bytes, extsst_bytes)."""
    n = len(strings)
    if dsst is None:
        dsst = max(8, -(-n // 128))
    records = []          # finished record data
    cur = bytearray(struct.pack("<II", total, n))
    rec_start = sst_pos   # stream position of the current record's header
    marks = []            # (ib, cbOffset) for every dsst-th string

    def flush():
        nonlocal cur, rec_start
        records.append(cur)
        rec_start += 4 + len(cur)
        cur = bytearray()

    for i, s in enumerate(strings):
        text = s.text
        high = s.high
        cch = len(text)
        flags = (0x01 if high else 0) | (0x08 if s.runs else 0) | (0x04 if s.ext else 0)
        head = struct.pack("<HB", cch, flags)
        if s.runs:
            head += struct.pack("<H", len(s.runs) // 4)
        if s.ext:
            head += struct.pack("<I", len(s.ext))
        size = 2 if high else 1
        # the header and the first character must be in the same record
        if len(cur) + len(head) + (size if cch else 0) > MAX_RECORD_DATA:
            flush()
        if i % dsst == 0:
            marks.append((rec_start + 4 + len(cur), 4 + len(cur)))
        cur += head
        enc = text.encode("utf-16-le") if high else text.encode("latin-1")
        p = 0
        while p < len(enc):
            room = (MAX_RECORD_DATA - len(cur)) // size * size
            if room <= 0:
                flush()
                cur.append(0x01 if high else 0x00)
                continue
            cur += enc[p:p + room]
            p += room
        for raw in (s.runs, s.ext):
            p = 0
            while p < len(raw):
                room = MAX_RECORD_DATA - len(cur)
                if room <= 0:
                    flush()
                    continue
                cur += raw[p:p + room]
                p += room
    records.append(cur)
    out = bytearray()
    for k, data in enumerate(records):
        out += rec(SST if k == 0 else CONTINUE, bytes(data))
    ext = bytearray(struct.pack("<H", dsst))
    for ib, cb in marks:
        ext += struct.pack("<IHH", ib, cb, 0)
    return bytes(out), rec(EXTSST, bytes(ext))


def xl_unicode_string(data, p, len_bytes=2):
    """Reads an XLUnicodeString (used by LABEL, FORMAT, BOUNDSHEET...). Returns (text, next_pos)."""
    if len_bytes == 2:
        cch = struct.unpack_from("<H", data, p)[0]
        p += 2
    else:
        cch = data[p]
        p += 1
    flags = data[p]
    p += 1
    if flags & 0x01:
        return data[p:p + 2 * cch].decode("utf-16-le", "replace"), p + 2 * cch
    return data[p:p + cch].decode("latin-1"), p + cch


def make_xl_unicode_string(text):
    if all(ord(c) < 256 for c in text):
        return struct.pack("<HB", len(text), 0) + text.encode("latin-1")
    return struct.pack("<HB", len(text), 1) + text.encode("utf-16-le")


def rk_value(rk):
    if rk & 0x02:
        v = rk >> 2
        if v & 0x20000000:
            v -= 0x40000000
        v = float(v)
    else:
        v = struct.unpack("<d", struct.pack("<Q", (rk & 0xFFFFFFFC) << 32))[0]
    return v / 100 if rk & 0x01 else v


# =====================================================================
# WORKBOOK
# =====================================================================
class Workbook:
    """The Workbook stream taken apart into what the engine needs."""

    def __init__(self, stream):
        self.stream = stream
        pos0, rt, data = next(iter_records(stream), (0, None, b""))
        if rt != BOF or len(data) < 4:
            raise XlsError("This .xls file is damaged (no workbook start).")
        version = struct.unpack_from("<H", data, 0)[0]
        if version != 0x0600:
            raise XlsError("This .xls file is in a very old Excel format (Excel 95 or earlier). "
                           "Open it in Excel and save it as 'Excel 97-2003 Workbook (*.xls)'.")
        self.globals_end = substream_end(stream, 0)
        self.records = []                       # (pos, type, data) of the global part
        self.sheets = []                        # dicts: name, pos, type, hidden, rec_index
        self.sst_range = None                   # (first record index, last record index)
        self.extsst_index = None
        self.xf_indexes = []
        self.format_indexes = []
        self.formats = {}
        self.window1 = None
        self.date1904 = False
        recs = list(iter_records(stream, 0, self.globals_end))
        i = 0
        while i < len(recs):
            pos, rt, data = recs[i]
            self.records.append(recs[i])
            if rt == FILEPASS:
                raise XlsError("This file is password-protected. Remove the password in Excel and try again.")
            if rt == BOUNDSHEET:
                ply = struct.unpack_from("<I", data, 0)[0]
                hidden = data[4] & 0x03
                kind = data[5]
                name, _ = xl_unicode_string(data, 6, len_bytes=1)
                self.sheets.append({"name": name, "pos": ply, "kind": kind, "hidden": hidden,
                                    "rec_index": len(self.records) - 1})
            elif rt == SST:
                first = len(self.records) - 1
                while i + 1 < len(recs) and recs[i + 1][1] == CONTINUE:
                    i += 1
                    self.records.append(recs[i])
                self.sst_range = (first, len(self.records) - 1)
            elif rt == EXTSST:
                self.extsst_index = len(self.records) - 1
            elif rt == XF:
                self.xf_indexes.append(len(self.records) - 1)
            elif rt == FORMAT:
                self.format_indexes.append(len(self.records) - 1)
                ifmt = struct.unpack_from("<H", data, 0)[0]
                self.formats[ifmt] = xl_unicode_string(data, 2)[0]
            elif rt == WINDOW1:
                self.window1 = data
            elif rt == DATEMODE:
                self.date1904 = bool(struct.unpack_from("<H", data, 0)[0])
            i += 1
        if self.sst_range:
            a, b = self.sst_range
            self.sst_total, self.sst = parse_sst([self.records[k][2] for k in range(a, b + 1)])
        else:
            self.sst_total, self.sst = 0, []

    def active_sheet(self):
        """Index (into self.sheets) of the sheet that was open when the file was saved."""
        if not self.sheets:
            raise XlsError("This .xls file has no sheets.")
        tab = struct.unpack_from("<H", self.window1, 10)[0] if self.window1 and len(self.window1) >= 12 else 0
        if tab < len(self.sheets) and self.sheets[tab]["kind"] == 0:
            return tab
        return next((k for k, s in enumerate(self.sheets) if s["kind"] == 0), 0)

    def sheet_bounds(self, k):
        start = self.sheets[k]["pos"]
        return start, substream_end(self.stream, start)

    def xf_format(self, ixfe):
        if 0 <= ixfe < len(self.xf_indexes):
            data = self.records[self.xf_indexes[ixfe]][2]
            return struct.unpack_from("<H", data, 2)[0]
        return 0

    def is_date_format(self, ifmt):
        if 14 <= ifmt <= 22 or 45 <= ifmt <= 47:
            return True
        code = self.formats.get(ifmt)
        if not code:
            return False
        code = re.sub(r'"[^"]*"|\\.|\[[^\]]*\]', "", code.split(";")[0]).lower()
        return bool(re.search(r"[dy]", code)) or ("m" in code and not re.search(r"[0#]", code))


# =====================================================================
# SHARED TEXT LIST WITH FAST PER-FILE FILLING
# =====================================================================
def build_sst_tracked(total, strings, sst_pos, dsst, track):
    """Like build_sst, and also returns where each tracked string's characters landed:
    {string index: [(offset in the SST bytes, number of bytes)]} (1-byte characters only)."""
    n = len(strings)
    records, cur = [], bytearray(struct.pack("<II", total, n))
    rec_start = sst_pos
    out_base = 0                 # bytes of finished records (with their 4-byte headers)
    marks, where = [], {}

    def flush():
        nonlocal cur, rec_start, out_base
        records.append(cur)
        rec_start += 4 + len(cur)
        out_base += 4 + len(cur)
        cur = bytearray()

    for i, s in enumerate(strings):
        text, high = s.text, s.high
        cch = len(text)
        flags = (0x01 if high else 0) | (0x08 if s.runs else 0) | (0x04 if s.ext else 0)
        head = struct.pack("<HB", cch, flags)
        if s.runs:
            head += struct.pack("<H", len(s.runs) // 4)
        if s.ext:
            head += struct.pack("<I", len(s.ext))
        size = 2 if high else 1
        if len(cur) + len(head) + (size if cch else 0) > MAX_RECORD_DATA:
            flush()
        if i % dsst == 0:
            marks.append((rec_start + 4 + len(cur), 4 + len(cur)))
        cur += head
        enc = text.encode("utf-16-le") if high else text.encode("latin-1")
        p = 0
        segs = [] if i in track else None
        while p < len(enc):
            room = (MAX_RECORD_DATA - len(cur)) // size * size
            if room <= 0:
                flush()
                cur.append(0x01 if high else 0x00)
                continue
            piece = enc[p:p + room]
            if segs is not None:
                segs.append((out_base + 4 + len(cur), len(piece)))
            cur += piece
            p += len(piece)
        if segs is not None:
            where[i] = segs
        for raw in (s.runs, s.ext):
            p = 0
            while p < len(raw):
                room = MAX_RECORD_DATA - len(cur)
                if room <= 0:
                    flush()
                    continue
                cur += raw[p:p + room]
                p += room
    records.append(cur)
    out = bytearray()
    for k, data in enumerate(records):
        out += rec(SST if k == 0 else CONTINUE, bytes(data))
    ext = bytearray(struct.pack("<H", dsst))
    for ib, cb in marks:
        ext += struct.pack("<IHH", ib, cb, 0)
    return bytes(out), rec(EXTSST, bytes(ext)), where


class SstFiller:
    """Makes the SST for each file. The layout depends only on how long the TxnIDs are, so it
    is worked out once per length and each file then just has its IDs written in."""

    def __init__(self, total, strings, sst_pos, dsst, slots):
        self.total, self.strings, self.sst_pos, self.dsst = total, strings, sst_pos, dsst
        self.slots = slots                  # [(string index, text with per-file markers)]
        self.cache = {}

    def build(self, txn_start, file_no=None, index=None):
        ids = [pat.render(marked, txn_start, file_no, index) for _i, marked in self.slots]
        lengths = {len(x) for x in ids}
        try:                                 # every character fits in one byte (Latin-1)
            "".join(ids).encode("latin-1")
            latin = True
        except UnicodeEncodeError:
            latin = False
        if len(lengths) == 1 and latin:
            ln = lengths.pop()
            if ln not in self.cache:
                strings = list(self.strings)
                for (i, _m), text in zip(self.slots, ids):
                    strings[i] = SstString(text)
                sst, ext, where = build_sst_tracked(self.total, strings, self.sst_pos, self.dsst,
                                                    {i for i, _m in self.slots})
                self.cache[ln] = (sst, ext, [where[i] for i, _m in self.slots])
            sst, ext, segs = self.cache[ln]
            out = bytearray(sst)
            for text, parts in zip(ids, segs):
                b = text.encode("latin-1")
                if len(parts) == 1:
                    a, n = parts[0]
                    out[a:a + n] = b
                else:
                    q = 0
                    for a, n in parts:
                        out[a:a + n] = b[q:q + n]
                        q += n
            return bytes(out), ext
        # IDs of different lengths in one file (the counter crosses a power of ten): full build
        strings = list(self.strings)
        for (i, _m), text in zip(self.slots, ids):
            strings[i] = SstString(text)
        return build_sst(self.total, strings, self.sst_pos, self.dsst)


# =====================================================================
# PLANNING THE CHANGES (once per template / per file to update)
# =====================================================================
def _serial(iso, date1904):
    """Excel's day number for a yyyy-mm-dd date."""
    import datetime
    d = datetime.date.fromisoformat(iso)
    base = datetime.date(1904, 1, 1) if date1904 else datetime.date(1899, 12, 30)
    return (d - base).days


def _cells_in(rt, data):
    """[(col, xf, payload)] for one cell record; payload is the RK value for MULRK."""
    if rt == MULRK:
        first = struct.unpack_from("<H", data, 2)[0]
        n = (len(data) - 6) // 6
        return [(first + j, struct.unpack_from("<H", data, 4 + 6 * j)[0],
                 struct.unpack_from("<I", data, 6 + 6 * j)[0]) for j in range(n)]
    if rt == MULBLANK:
        first = struct.unpack_from("<H", data, 2)[0]
        n = (len(data) - 6) // 2
        return [(first + j, struct.unpack_from("<H", data, 4 + 2 * j)[0], None) for j in range(n)]
    return [(struct.unpack_from("<H", data, 2)[0], struct.unpack_from("<H", data, 4)[0], None)]


def _mul_records(rt, row, cells):
    """Rebuilds MULRK/MULBLANK pieces (single cells become RK/BLANK)."""
    if not cells:
        return []
    if len(cells) == 1:
        c, xf, v = cells[0]
        if rt == MULRK:
            return [(RK, struct.pack("<HHHI", row, c, xf, v))]
        return [(BLANK, struct.pack("<HHH", row, c, xf))]
    body = struct.pack("<HH", row, cells[0][0])
    for c, xf, v in cells:
        body += struct.pack("<HI", xf, v) if rt == MULRK else struct.pack("<H", xf)
    body += struct.pack("<H", cells[-1][0])
    return [(rt, body)]


def _runs_of(cells):
    """Splits a sorted list of (col, xf, v) into runs of consecutive columns."""
    runs, cur = [], []
    for c in cells:
        if cur and c[0] != cur[-1][0] + 1:
            runs.append(cur)
            cur = []
        cur.append(c)
    if cur:
        runs.append(cur)
    return runs


RECALCID = 0x01C1


def _recalc_on_open(buf):
    """Excel recalculates an .xls on open when its calc engine id is older than Excel's own;
    id 0 makes every formula show results worked out from the new values, at the same size."""
    for pos, rt, data in iter_records(bytes(buf)):
        if rt == RECALCID and len(data) >= 8:
            struct.pack_into("<I", buf, pos + 4 + 4, 0)
    return buf


class Plan:
    """Everything needed to write each file: built once, then used for every file."""
    pass


def plan_changes(file_bytes, targets, value_of, date_xf_fmt_code, column_letters):
    """
    targets: {(row0, col0): spec}, spec = ("txn", prefix, k) | ("text", value) | ("date", serial, fmt)
    Returns a Plan. Raises XlsError / ValueError with a message for the person using the app.
    """
    cf = CompoundFile(file_bytes)
    wbi = cf.workbook_index()
    stream, _chain = cf.read_stream(wbi)
    wb = Workbook(stream)
    k_sheet = wb.active_sheet()
    sheet = wb.sheets[k_sheet]
    s0, s1 = wb.sheet_bounds(k_sheet)
    rows_needed = {r for r, _c in targets}
    cols_needed = {c for _r, c in targets}

    # --- the active sheet's records
    recs = [[rt, data] for _p, rt, data in iter_records(stream, s0, s1)]
    uses_dbcell = any(rt == DBCELL for rt, _d in recs)

    # --- how many cells point at each shared text entry, in every worksheet
    refs = {}
    for sh in wb.sheets:
        a = sh["pos"]
        if a >= len(stream):
            continue
        b = substream_end(stream, a)
        for _p, rt, data in iter_records(stream, a, b):
            if rt == LABELSST:
                i = struct.unpack_from("<I", data, 6)[0]
                refs[i] = refs.get(i, 0) + 1

    # --- find the records holding target cells
    row_rec = {}                      # row -> record index of its ROW record
    row_cells = {}                    # row -> [(first col, last col, record index)]
    found = {}                        # (row, col) -> record index
    last_cell_index = None
    j = 0
    while j < len(recs):
        rt, data = recs[j]
        if rt == ROW:
            row_rec[struct.unpack_from("<H", data, 0)[0]] = j
        elif rt in CELL_TYPES:
            r = struct.unpack_from("<H", data, 0)[0]
            cells = _cells_in(rt, data)
            row_cells.setdefault(r, []).append((cells[0][0], cells[-1][0], j))
            last_cell_index = j
            if r in rows_needed:
                for c, _xf, _v in cells:
                    if (r, c) in targets:
                        found[(r, c)] = j
        j += 1

    # --- shared text list: which entries can simply get the new text
    strings = list(wb.sst)
    total = wb.sst_total
    by_entry = {}
    for rc, j in found.items():
        rt, data = recs[j]
        if rt == LABELSST:
            by_entry.setdefault(struct.unpack_from("<I", data, 6)[0], []).append(rc)
    entry_for = {}                     # (row, col) -> entry index for the new text
    slots = []                         # (entry index, prefix, k) for TxnIDs
    keep_record = set()                # target cells whose record stays exactly as it is
    for idx, cells in by_entry.items():
        specs = [targets[rc] for rc in cells]
        if any(sp[0] == "date" for sp in specs):
            continue
        if refs.get(idx, 0) != len(cells):
            continue
        if specs[0][0] in ("txn", "dyn"):
            if len(cells) != 1:
                continue
            strings[idx] = SstString("0" * 0)            # filled per file
            slots.append((idx, _marked(specs[0])))
        else:
            if len({sp[1] for sp in specs}) != 1:
                continue
            strings[idx] = SstString(specs[0][1])
        for rc in cells:
            entry_for[rc] = idx
            keep_record.add(rc)

    # every other text target gets a new entry (one per distinct fixed text)
    text_entries = {}
    for rc in sorted(targets):
        if rc in keep_record:
            continue
        sp = targets[rc]
        if sp[0] in ("txn", "dyn"):
            strings.append(SstString(""))
            slots.append((len(strings) - 1, _marked(sp)))
            entry_for[rc] = len(strings) - 1
        elif sp[0] == "text":
            if sp[1] not in text_entries:
                strings.append(SstString(sp[1]))
                text_entries[sp[1]] = len(strings) - 1
            entry_for[rc] = text_entries[sp[1]]

    # --- real Excel dates need a date style (a copy of the cell's own style)
    xf_new = []                         # data of XF records to add
    fmt_new = []                        # (ifmt, code)
    xf_cache = {}
    code_ids = {code: i for i, code in wb.formats.items()}

    def date_xf(old_xf, fmt):
        key = (old_xf, fmt)
        if key in xf_cache:
            return xf_cache[key]
        code = date_xf_fmt_code(fmt)
        if code not in code_ids:
            new_id = max([163] + list(code_ids.values())) + 1
            code_ids[code] = new_id
            fmt_new.append((new_id, code))
        ifmt = code_ids[code]
        base_i = old_xf if 0 <= old_xf < len(wb.xf_indexes) else 15 if len(wb.xf_indexes) > 15 else 0
        data = bytearray(wb.records[wb.xf_indexes[base_i]][2])
        struct.pack_into("<H", data, 2, ifmt)
        flags = struct.unpack_from("<H", data, 4)[0]
        if flags & 0x0004:                  # a style, not a cell format: make a cell format of it
            flags = (flags & 0x000B) | (base_i << 4)
            flags &= ~0x0004
        flags &= ~0x0008                    # no "text" apostrophe
        struct.pack_into("<H", data, 4, flags)
        data[9] |= 0x04                     # the number format is set on this cell format
        xf_new.append(bytes(data))
        idx = len(wb.xf_indexes) + len(xf_new) - 1
        if idx >= 4050:
            raise XlsError("The template has too many cell styles to add a date style (Excel's limit is 4,050).")
        xf_cache[key] = idx
        return idx

    # --- new cell records
    colinfo = [struct.unpack_from("<HHHH", d, 0)[:2] + (struct.unpack_from("<H", d, 6)[0],)
               for rt, d in recs if rt == COLINFO]

    def default_xf(r, c):
        j = row_rec.get(r)
        if j is not None:
            data = recs[j][1]
            flags = struct.unpack_from("<I", data, 12)[0]
            if flags & 0x80:                 # the row has its own format
                return (flags >> 16) & 0x0FFF
        for a, b, xf in colinfo:
            if a <= c <= b:
                return xf
        return 15

    def new_cell(r, c, xf):
        sp = targets[(r, c)]
        if sp[0] == "date":
            serial = sp[1] if isinstance(sp[1], int) else _serial(sp[1], wb.date1904)
            return (RK, struct.pack("<HHHI", r, c, date_xf(xf, sp[2]), ((serial & 0x3FFFFFFF) << 2) | 0x02))
        return (LABELSST, struct.pack("<HHHI", r, c, xf, entry_for[(r, c)]))

    replace = {}                       # record index -> list of new records
    drop = set()
    total_delta = 0
    shared_master_hit = False
    for j in sorted(set(found.values())):
        rt, data = recs[j]
        r = struct.unpack_from("<H", data, 0)[0]
        cells = _cells_in(rt, data)
        hit = [(c, xf, v) for c, xf, v in cells if (r, c) in targets]
        if rt == LABELSST and all((r, c) in keep_record for c, _x, _v in hit):
            continue
        if rt == FORMULA:
            k = j + 1
            while k < len(recs) and recs[k][0] in FORMULA_FOLLOWERS:
                if recs[k][0] in (SHRFMLA, ARRAY, TABLE):
                    shared_master_hit = True
                drop.add(k)
                k += 1
        if rt in (MULRK, MULBLANK):
            out = []
            keep = []
            for c, xf, v in cells:
                if (r, c) in targets:
                    for run in _runs_of(keep):
                        out += _mul_records(rt, r, run)
                    keep = []
                    out.append(new_cell(r, c, xf))
                else:
                    keep.append((c, xf, v))
            for run in _runs_of(keep):
                out += _mul_records(rt, r, run)
            replace[j] = out
        else:
            c, xf, _v = cells[0]
            replace[j] = [new_cell(r, c, xf)]
        if rt == LABELSST:
            old = struct.unpack_from("<I", data, 6)[0]
            refs[old] -= 1
            if refs[old] == 0 and old < len(wb.sst):
                strings[old] = SstString("")          # no longer used: emptied
        total_delta += sum(1 for t, _d in replace[j] if t == LABELSST) - (1 if rt == LABELSST else 0)
    if shared_master_hit:
        raise XlsError("One of the columns you're updating holds a formula that other cells share. "
                       "Clear that column in the template (or pick a different column) and try again.")

    # --- target cells that don't exist yet
    missing = sorted(rc for rc in targets if rc not in found)
    insert_before = {}                 # record index -> [records]
    new_rows = {}                      # row -> ROW record data (rows that had no ROW record)
    tail_cells = []                    # cells for rows past the end of the cell table
    for r, c in missing:
        rec_new = new_cell(r, c, default_xf(r, c))
        total_delta += 1 if rec_new[0] == LABELSST else 0
        spans = row_cells.get(r)
        if spans:
            after = [j for a, b, j in spans if a < c]
            if after:
                j = max(after)
                k = j + 1
                while k < len(recs) and recs[k][0] in FORMULA_FOLLOWERS:
                    k += 1
                insert_before.setdefault(k, []).append(rec_new)
            else:
                insert_before.setdefault(min(j for a, b, j in spans), []).append(rec_new)
            jr = row_rec.get(r)
            if jr is not None:
                d = bytearray(recs[jr][1])
                lo, hi = struct.unpack_from("<HH", d, 2)
                struct.pack_into("<HH", d, 2, min(lo, c), max(hi, c + 1))
                recs[jr][1] = bytes(d)
            continue
        # the row has no cells: put the cell where that row's cells would be
        if r not in row_rec and r not in new_rows:
            new_rows[r] = None
        later = [min(j for a, b, j in sp) for rr, sp in row_cells.items() if rr > r and rr // 32 == r // 32]
        if later:
            insert_before.setdefault(min(later), []).append(rec_new)
        else:
            tail_cells.append((r, rec_new))
        row_cells.setdefault(r, [])
        jr = row_rec.get(r)
        if jr is not None:
            d = bytearray(recs[jr][1])
            lo, hi = struct.unpack_from("<HH", d, 2)
            if lo == hi:
                struct.pack_into("<HH", d, 2, c, c + 1)
            else:
                struct.pack_into("<HH", d, 2, min(lo, c), max(hi, c + 1))
            recs[jr][1] = bytes(d)

    # --- rebuild the sheet's record list
    out_recs = []
    for j, (rt, data) in enumerate(recs):
        if j in insert_before:
            out_recs.extend(insert_before[j])
        if j in drop:
            continue
        if j in replace:
            out_recs.extend(replace[j])
        else:
            out_recs.append((rt, data))
    if new_rows or tail_cells:
        out_recs = _place_new_rows(out_recs, new_rows, tail_cells, uses_dbcell)
    out_recs = _fix_dimensions(out_recs, targets)
    sheet_bytes = _serialize_sheet(out_recs, uses_dbcell)

    # --- globals: new FORMAT / XF records, shared text list
    g = wb.records
    a_sst, b_sst = wb.sst_range if wb.sst_range else (None, None)
    if a_sst is None:
        raise XlsError("This .xls file has no shared text list (it was not saved by Excel). "
                       "Open it in Excel and save it again, then use it as the template.")
    last_fmt = wb.format_indexes[-1] if wb.format_indexes else (wb.xf_indexes[0] - 1)
    last_xf = wb.xf_indexes[-1]
    pre, mid, post = bytearray(), bytearray(), bytearray()
    sheet_fields = {}                    # sheet number -> offset of lbPlyPos in pre
    ext_i = wb.extsst_index
    for gi, (pos, rt, data) in enumerate(g):
        part = pre if gi < a_sst else (None if gi <= b_sst else (mid if ext_i is not None and gi < ext_i else
                                                                 (None if gi == ext_i else post)))
        if part is None:
            continue
        if rt == BOUNDSHEET:
            k = next(n for n, sh in enumerate(wb.sheets) if sh["rec_index"] == gi)
            sheet_fields[k] = len(part) + 4
        part += rec(rt, data)
        if gi == last_fmt and fmt_new:
            for ifmt, code in fmt_new:
                part += rec(FORMAT, struct.pack("<H", ifmt) + make_xl_unicode_string(code))
        if gi == last_xf and xf_new:
            for d in xf_new:
                part += rec(XF, d)
    if ext_i is None:
        raise XlsError("This .xls file is missing part of its text index. Open it in Excel and save it again.")
    dsst = struct.unpack_from("<H", g[ext_i][2], 0)[0] if len(g[ext_i][2]) >= 2 else 8
    if -(-len(strings) // max(dsst, 1)) > 128:
        dsst = max(8, -(-len(strings) // 128))

    # --- everything after the global part: sheets and anything else, in file order
    rest = bytearray()
    index_fields = []                    # (offset in rest, position relative to rest start)
    ply_rel = {}
    order = sorted(range(len(wb.sheets)), key=lambda n: wb.sheets[n]["pos"])
    p = wb.globals_end
    for n in order:
        sh = wb.sheets[n]
        a = sh["pos"]
        if a < p or a >= len(stream):
            continue
        rest += stream[p:a]
        b = substream_end(stream, a)
        body = sheet_bytes if n == k_sheet else stream[a:b]
        ply_rel[n] = len(rest)
        base = len(rest)
        # INDEX record: absolute positions, kept relative here and fixed per file
        for q, rt, data in iter_records(body, 0, len(body)):
            if rt == INDEX:
                cnt = (len(data) - 16) // 4
                old_start = 0 if n == k_sheet else a
                for f in range(cnt):
                    v = struct.unpack_from("<I", data, 16 + 4 * f)[0]
                    index_fields.append((base + q + 4 + 16 + 4 * f, base + (v - old_start if n != k_sheet else v)))
                dv = struct.unpack_from("<I", data, 12)[0]
                if dv:
                    index_fields.append((base + q + 4 + 12, base + (dv - old_start if n != k_sheet else dv)))
                break
            if rt in (ROW,) or rt in CELL_TYPES:
                break
        rest += body
        p = b
    rest += stream[p:]

    plan = Plan()
    plan.file_bytes = file_bytes
    plan.wbi = wbi
    if any(rt == FORMULA for _p, rt, _d in iter_records(stream)):
        pre, mid, post = (_recalc_on_open(bytearray(x)) for x in (pre, mid, post))
    plan.pre, plan.mid, plan.post = bytes(pre), bytes(mid), bytes(post)
    plan.sheet_fields = sheet_fields
    plan.ply_rel = ply_rel
    plan.rest = bytes(rest)
    plan.index_fields = index_fields
    plan.filler = SstFiller(total + total_delta, strings, len(pre), dsst, slots)
    plan.txn_count = len(set().union(*[pat.n_offsets(m) for _i, m in slots]) if slots else set())
    plan.p_count = len(set().union(*[pat.p_offsets(m) for _i, m in slots]) if slots else set())
    plan.r_count = len(set().union(*[pat.r_offsets(m) for _i, m in slots]) if slots else set())
    plan.sheet_name = sheet["name"]
    return plan


def _place_new_rows(out_recs, new_rows, tail_cells, uses_dbcell):
    """Adds ROW records for rows that had none, and the cells of rows past the cell table.
    Rows are kept in blocks of 32 (rows 0-31, 32-63, ...), as Excel does."""
    # take the cell table apart into blocks
    first = next((i for i, (rt, _d) in enumerate(out_recs) if rt == ROW or rt in CELL_TYPES), None)
    if first is None:
        first = next(i for i, (rt, _d) in enumerate(out_recs) if rt == DIMENSIONS) + 1
    last = first - 1
    for i in range(first, len(out_recs)):
        rt = out_recs[i][0]
        if rt == ROW or rt in CELL_TYPES or rt in FORMULA_FOLLOWERS or rt == DBCELL:
            last = i
        else:
            break
    table = out_recs[first:last + 1]
    rows, cells = {}, {}
    order = []
    cur_row = None
    for rt, data in table:
        if rt == ROW:
            rows[struct.unpack_from("<H", data, 0)[0]] = data
        elif rt in CELL_TYPES:
            cur_row = struct.unpack_from("<H", data, 0)[0]
            cells.setdefault(cur_row, []).append((rt, data))
        elif rt in FORMULA_FOLLOWERS:
            cells[cur_row].append((rt, data))
    template_row = next(iter(rows.values()), None)
    for r in new_rows:
        if r not in rows:
            cols = [struct.unpack_from("<H", d, 2)[0] for t, d in cells.get(r, []) if t in CELL_TYPES]
            cols += [struct.unpack_from("<H", d, 2)[0] for rr, (t, d) in tail_cells if rr == r]
            lo, hi = (min(cols), max(cols) + 1) if cols else (0, 0)
            if template_row:
                d = bytearray(template_row)
                struct.pack_into("<HHH", d, 0, r, lo, hi)
                fl = struct.unpack_from("<I", d, 12)[0]
                fl &= ~(0x80 | 0x40 | 0x20 | 0x10 | 0x07)      # plain row: no own format/height/outline
                struct.pack_into("<I", d, 12, fl | 0x0100)
                rows[r] = bytes(d)
            else:
                rows[r] = struct.pack("<HHHHHHI", r, lo, hi, 0x00FF, 0, 0, 0x000F0100)
    for r, cell in tail_cells:
        cells.setdefault(r, []).append(cell)
    for r in list(cells):
        units = []                                  # a cell with the records that belong to it
        for t, d in cells[r]:
            if t in CELL_TYPES or not units:
                units.append([(t, d)])
            else:
                units[-1].append((t, d))
        units.sort(key=lambda u: struct.unpack_from("<H", u[0][1], 2)[0])
        cells[r] = [x for u in units for x in u]
    new_table = []
    all_rows = sorted(set(rows) | set(cells))
    blocks = {}
    for r in all_rows:
        blocks.setdefault(r // 32, []).append(r)
    for b in sorted(blocks):
        rs = blocks[b]
        new_table += [(ROW, rows[r]) for r in rs if r in rows]
        for r in rs:
            new_table += cells.get(r, [])
        if uses_dbcell:
            new_table.append((DBCELL, b""))
    return out_recs[:first] + new_table + out_recs[last + 1:]


def _fix_dimensions(out_recs, targets):
    rmax = max(r for r, _c in targets) + 1
    cmax = max(c for _r, c in targets) + 1
    rmin = min(r for r, _c in targets)
    cmin = min(c for _r, c in targets)
    for i, (rt, data) in enumerate(out_recs):
        if rt == DIMENSIONS and len(data) >= 12:
            r1, r2, c1, c2 = struct.unpack_from("<IIHH", data, 0)
            if r2 == 0:                                  # empty sheet
                r1, c1 = rmin, cmin
            d = bytearray(data)
            struct.pack_into("<IIHH", d, 0, min(r1, rmin), max(r2, rmax), min(c1, cmin), max(c2, cmax))
            out_recs[i] = (rt, bytes(d))
            break
    return out_recs


def _serialize_sheet(out_recs, uses_dbcell):
    """Writes a sheet's records, filling in the row index (DBCELL records) and the INDEX
    record (positions relative to the sheet's start)."""
    # sizes first (DBCELL and INDEX sizes depend on the blocks)
    blocks = []                      # per block: (record indexes of ROWs, cell record indexes, dbcell index)
    cur_rows, cur_cells = [], []
    for i, (rt, data) in enumerate(out_recs):
        if rt == ROW:
            if cur_cells and not uses_dbcell:
                blocks.append((cur_rows, cur_cells, None))
                cur_rows, cur_cells = [], []
            cur_rows.append(i)
        elif rt in CELL_TYPES or rt in FORMULA_FOLLOWERS:
            cur_cells.append(i)
        elif rt == DBCELL:
            blocks.append((cur_rows, cur_cells, i))
            cur_rows, cur_cells = [], []
    n_db = sum(1 for b in blocks if b[2] is not None)
    sizes = []
    for rt, data in out_recs:
        if rt == INDEX:
            sizes.append(4 + 16 + 4 * n_db)
        elif rt == DBCELL:
            sizes.append(None)       # filled below
        else:
            sizes.append(4 + len(data))
    # DBCELL size = 4 + 4 + 2 per row that has cells
    row_of = {}
    for rows_i, cells_i, db in blocks:
        if db is None:
            continue
        with_cells = []
        seen = set()
        for i in cells_i:
            rt, data = out_recs[i]
            if rt in CELL_TYPES:
                r = struct.unpack_from("<H", data, 0)[0]
                if r not in seen:
                    seen.add(r)
                    with_cells.append(i)
        row_of[db] = with_cells
        sizes[db] = 4 + 4 + 2 * len(with_cells)
    pos = []
    p = 0
    for s in sizes:
        pos.append(p)
        p += s
    out = bytearray()
    db_positions = [pos[b[2]] for b in blocks if b[2] is not None]
    rows_all = [struct.unpack_from("<H", out_recs[i][1], 0)[0] for b in blocks for i in b[0]]
    defcol = next((pos[i] for i, (rt, _d) in enumerate(out_recs) if rt == DEFCOLWIDTH), 0)
    for i, (rt, data) in enumerate(out_recs):
        if rt == INDEX:
            r_mic = min(rows_all) if rows_all else 0
            r_mac = max(rows_all) + 1 if rows_all else 0
            keep_def = struct.unpack_from("<I", data, 12)[0] if len(data) >= 16 else 0
            body = struct.pack("<IIII", 0, r_mic, r_mac, defcol if keep_def else 0)
            body += b"".join(struct.pack("<I", x) for x in db_positions)
            out += rec(INDEX, body)
        elif rt == DBCELL:
            blk = next(b for b in blocks if b[2] == i)
            first_row = pos[blk[0][0]] if blk[0] else pos[i]
            body = struct.pack("<I", pos[i] - first_row)
            starts = row_of[i]
            prev = None
            for k, ci in enumerate(starts):
                if k == 0:                  # from the 2nd ROW record (ROW records are 20 bytes)
                    off = pos[ci] - (first_row + 20)
                else:
                    off = pos[ci] - pos[prev]
                body += struct.pack("<H", max(0, off) & 0xFFFF)
                prev = ci
            out += rec(DBCELL, body)
        else:
            out += rec(rt, data)
    return bytes(out)


def _marked(spec):
    """("txn", prefix, k) or ("dyn", marked text, k) as text with per-file markers."""
    if spec[0] == "txn":
        return f"{spec[1]}{pat.OPEN}{spec[2]}{pat.CLOSE}"
    return spec[1]


def write_file(plan, txn_start, writer=None, file_no=None, index=None):
    """The bytes of one finished file. writer: a StreamWriter to reuse between files."""
    sst, ext = plan.filler.build(txn_start, file_no, index)
    pre = bytearray(plan.pre)
    g_len = len(pre) + len(sst) + len(plan.mid) + len(ext) + len(plan.post)
    for n, off in plan.sheet_fields.items():
        if n in plan.ply_rel:
            struct.pack_into("<I", pre, off, g_len + plan.ply_rel[n])
    rest = bytearray(plan.rest)
    for off, rel in plan.index_fields:
        struct.pack_into("<I", rest, off, g_len + rel)
    stream = bytes(pre) + sst + plan.mid + ext + plan.post + bytes(rest)
    if writer is None:
        cf = CompoundFile(plan.file_bytes)
        writer = StreamWriter(cf, plan.wbi)
    return writer.build(stream)


# =====================================================================
# READING FOR THE APP (preview, folder scan)
# =====================================================================
def _cell_value(wb, rt, data, following):
    if rt == LABELSST:
        i = struct.unpack_from("<I", data, 6)[0]
        return wb.sst[i].text if i < len(wb.sst) else ""
    if rt in (LABEL, RSTRING):
        return xl_unicode_string(data, 6)[0]
    if rt == NUMBER:
        return _num(wb, struct.unpack_from("<H", data, 4)[0], struct.unpack_from("<d", data, 6)[0])
    if rt == RK:
        return _num(wb, struct.unpack_from("<H", data, 4)[0], rk_value(struct.unpack_from("<I", data, 6)[0]))
    if rt == BOOLERR:
        v, is_err = data[6], data[7]
        return {0x00: "#NULL!", 0x07: "#DIV/0!", 0x0F: "#VALUE!", 0x17: "#REF!", 0x1D: "#NAME?",
                0x24: "#NUM!", 0x2A: "#N/A"}.get(v, "#ERR") if is_err else ("TRUE" if v else "FALSE")
    if rt == FORMULA:
        res = data[6:14]
        if res[6:8] == b"\xff\xff":
            kind = res[0]
            if kind == 0 and following is not None:
                return xl_unicode_string(following, 0)[0]
            if kind == 1:
                return "TRUE" if res[2] else "FALSE"
            if kind == 3:
                return ""
            return "#ERR"
        return _num(wb, struct.unpack_from("<H", data, 4)[0], struct.unpack("<d", res)[0])
    return ""


def _num(wb, xf, v):
    if wb.is_date_format(wb.xf_format(xf)) and 0 < v < 2958466:
        import datetime
        base = datetime.date(1904, 1, 1) if wb.date1904 else datetime.date(1899, 12, 30)
        return (base + datetime.timedelta(days=int(v))).isoformat()
    return str(int(v)) if float(v).is_integer() else repr(v)


def preview(path, rows=8):
    """(first rows as text, (last row, last column), active sheet name)."""
    with open(path, "rb") as f:
        data = f.read()
    cf = CompoundFile(data)
    stream, _ = cf.read_stream(cf.workbook_index())
    wb = Workbook(stream)
    k = wb.active_sheet()
    s0, s1 = wb.sheet_bounds(k)
    grid = {}
    dims = (0, 0)
    pending = None
    for _p, rt, d in iter_records(stream, s0, s1):
        if pending is not None:
            r, c, prt, pd = pending
            grid[(r, c)] = _cell_value(wb, prt, pd, d if rt == STRING else None)
            pending = None
        if rt == DIMENSIONS and len(d) >= 12:
            r1, r2, c1, c2 = struct.unpack_from("<IIHH", d, 0)
            dims = (r2, c2)
        elif rt in CELL_TYPES:
            r = struct.unpack_from("<H", d, 0)[0]
            if r >= rows:
                if r >= rows + 32:
                    break
                continue
            if rt == FORMULA:
                pending = (r, struct.unpack_from("<H", d, 2)[0], rt, d)
                continue
            if rt in (MULRK, MULBLANK):
                for c, xf, v in _cells_in(rt, d):
                    grid[(r, c)] = _num(wb, xf, rk_value(v)) if rt == MULRK else ""
                continue
            grid[(r, struct.unpack_from("<H", d, 2)[0])] = _cell_value(wb, rt, d, None)
    ncols = max([c for _r, c in grid] + [-1]) + 1
    out = []
    for r in range(min(rows, dims[0] or rows)):
        out.append([grid.get((r, c), "") for c in range(ncols)])
    while out and not any(out[-1]):
        out.pop()
    return out, dims, wb.sheets[k]["name"]


def text_cells(file_bytes):
    """{(row 1-based, col 0-based): text} for the text cells of the sheet that was open when
    the file was saved (numbers, dates and formulas are left out)."""
    cf = CompoundFile(file_bytes)
    stream, _ = cf.read_stream(cf.workbook_index())
    wb = Workbook(stream)
    s0, s1 = wb.sheet_bounds(wb.active_sheet())
    out = {}
    for _p, rt, d in iter_records(stream, s0, s1):
        if rt in (LABELSST, LABEL, RSTRING):
            r, c = struct.unpack_from("<HH", d, 0)
            out[(r + 1, c)] = _cell_value(wb, rt, d, None)
    return out


def quick_info(path):
    """(last row, active sheet name) without reading the shared text list."""
    with open(path, "rb") as f:
        data = f.read()
    cf = CompoundFile(data)
    stream, _ = cf.read_stream(cf.workbook_index())
    pos0, rt, d = next(iter_records(stream), (0, None, b""))
    if rt != BOF or struct.unpack_from("<H", d, 0)[0] != 0x0600:
        raise XlsError("old or damaged .xls file")
    sheets, window1 = [], None
    for _p, rt, d in iter_records(stream):
        if rt == BOUNDSHEET:
            sheets.append((struct.unpack_from("<I", d, 0)[0], d[5], xl_unicode_string(d, 6, 1)[0]))
        elif rt == WINDOW1:
            window1 = d
        elif rt in (SST, EOF_):
            break
    if not sheets:
        raise XlsError("no sheets")
    tab = struct.unpack_from("<H", window1, 10)[0] if window1 and len(window1) >= 12 else 0
    if tab >= len(sheets) or sheets[tab][1] != 0:
        tab = next((i for i, s in enumerate(sheets) if s[1] == 0), 0)
    rows = None
    for _p, rt, d in iter_records(stream, sheets[tab][0]):
        if rt == DIMENSIONS and len(d) >= 12:
            rows = struct.unpack_from("<I", d, 4)[0]
            break
        if rt == EOF_ or rt == ROW:
            break
    return rows, sheets[tab][2]

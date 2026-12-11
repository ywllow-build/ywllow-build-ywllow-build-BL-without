r"""
BulkFileGenerator.py: starts the Bulk File Generator.

Double-click the .exe (or run `python BulkFileGenerator.py`): the app opens in its own
window (Microsoft Edge WebView2, part of Windows 10 and 11). The page calls this program
directly through the window: no web server is started and no network port is opened.
Closing the window stops the app; if a batch is still running, it asks first.
Nothing leaves this computer.

The project list (config.json) and the page (ui.html) are built INTO the .exe by
build_exe.bat (see make_bundle.py), so people using the .exe see no .py, .json or
.html files. To change the projects: edit config.json in the build folder and build again.

Where projects are kept: Projects\<project>\ next to the .exe (or in
Documents\BulkFileGenerator when that folder can't be written to), or in the shared
folder from config.json. Each project has its Tracker\ (numbers used), Output\ (default
place for generated files) and its saved settings.
"""
import json
import multiprocessing
import os
import re
import shutil
import socket
import subprocess
import sys
import tempfile
import threading
import time
import traceback
import uuid
import zipfile
import base64
import io
import logging
from logging.handlers import RotatingFileHandler
from urllib.parse import parse_qs, urlparse

import bulk_engine as be
import replace_support as rsup

try:
    # _bundled.py only exists while build_exe.bat runs (make_bundle.py writes it, then it is packed into
    # the .exe and deleted), so code editors can't find it. That's expected: the line below tells them so.
    import _bundled  # type: ignore  # noqa: F401  (project list + page, compiled into the .exe)
except ImportError:      # running from source: read config.json and ui.html from this folder
    _bundled = None

APP_NAME = "Bulk File Generator"
REQUIRED_ENGINE_VERSION = 24


def engine_mismatch():
    """bulk_engine.py, BulkFileGenerator.py and ui.html must come from the same version."""
    found = getattr(be, "ENGINE_VERSION", None)
    if found != REQUIRED_ENGINE_VERSION:
        return (f"The app's files don't match: bulk_engine.py is version {found or 'old'}, "
                f"BulkFileGenerator.py needs version {REQUIRED_ENGINE_VERSION}. Replace bulk_engine.py, "
                f"BulkFileGenerator.py and ui.html with the same latest copies, then run build_exe.bat again.")
    return None
MAX_UPLOAD_BYTES = 100 * 1024 * 1024


# ----------------------------------------------------------------- paths
def app_dir():
    """Folder of the .exe when frozen, else folder of this script."""
    if getattr(sys, "frozen", False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))


def resource_path(name):
    """Bundled read-only files (ui.html) live in _MEIPASS when frozen."""
    base = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
    return os.path.join(base, name)


def _is_temporary(path):
    """Windows runs an .exe opened from inside a zip (or a download preview) from a temp folder
    that is deleted afterwards; projects saved there would be lost."""
    if os.name != "nt":
        return False
    p = os.path.normcase(os.path.abspath(path))
    tmp = os.path.normcase(os.path.abspath(tempfile.gettempdir()))
    return (p == tmp or p.startswith(tmp + os.sep)
            or any(m in p for m in ("\\temp\\", "\\rar$", "\\7zo", "\\inetcache\\", "\\temporary internet files\\")))


def _writable(folder):
    try:
        os.makedirs(folder, exist_ok=True)
        probe = os.path.join(folder, f".write_test_{os.getpid()}")
        with open(probe, "w") as f:
            f.write("ok")
        os.remove(probe)
        return True
    except OSError:
        return False


def data_dir():
    """Where Projects\\ lives: next to the .exe, unless that folder is temporary or read-only;
    then Documents\\BulkFileGenerator, so projects and counters are never lost."""
    base = app_dir()
    if not _is_temporary(base) and _writable(os.path.join(base, "Projects")):
        return base
    alt = os.path.join(os.path.expanduser("~"), "Documents", "BulkFileGenerator")
    os.makedirs(alt, exist_ok=True)
    return alt


BASE_DIR = app_dir()
DATA_DIR = data_dir()
CONFIG_PATH = os.path.join(BASE_DIR, "config.json")
OLD_TRACKER_ROOT = os.path.join(BASE_DIR, "Tracker")          # before engine 18: Tracker\\<project>
PROJECTS_ROOT = os.path.join(DATA_DIR, "Projects")
KNOWN_TYPES = (".xlsx", ".xls", ".txt", ".csv", ".dat", ".in")
USED_TEXTS_FILE = "used_names_and_txnids.json"
RESET_LOG = "reset_log.txt"
PROJECT_FILE = "project.json"
DEFAULT_PROJECT_START = 99999999
UPLOAD_DIR = tempfile.mkdtemp(prefix="bulkgen_uploads_")

UPDATE_TASK = "Update file names / column data"
CREATE_TASK = "Create new bulk files"
BUILT_IN_TASKS = {
    "Create new bulk files": {"extensions": [".xlsx", ".xls", ".txt", ".csv"], "kind": "create"},
    UPDATE_TASK: {"extensions": [".xlsx", ".xls", ".txt", ".csv"], "kind": "update"},
}
DEFAULT_SHARED = {"use": False, "path": "\\\\fileserver\\Teams\\BulkFileGenerator"}
DEFAULT_CONFIG = {
    "projects": ["Project Alpha", "Project Beta", "Project Gamma"],
    "tasks": BUILT_IN_TASKS,
}


def _complete_config(cfg):
    """Fills in defaults and any built-in task the config doesn't list yet.
    Returns (cfg, whether a built-in task had to be added)."""
    cfg.setdefault("projects", DEFAULT_CONFIG["projects"])
    shared = cfg.setdefault("shared_folder", dict(DEFAULT_SHARED))
    if not isinstance(shared, dict):
        cfg["shared_folder"] = shared = dict(DEFAULT_SHARED)
    for k, v in DEFAULT_SHARED.items():
        shared.setdefault(k, v)
    free = cfg.setdefault("free_projects", {})
    if not isinstance(free, dict):
        cfg["free_projects"] = free = {}
    for name in free:
        if name not in cfg["projects"]:
            cfg["projects"].append(name)
    tasks = cfg.setdefault("tasks", {})
    added = False
    for name, spec in BUILT_IN_TASKS.items():
        if name not in tasks:
            tasks[name] = dict(spec)
            added = True
    for name, spec in tasks.items():
        spec.setdefault("kind", "update" if name == UPDATE_TASK else "create")
        spec.setdefault("extensions", [".xlsx"])
        # the built-in tasks also handle .xls (since engine 8) and .txt (since engine 9)
        if name in BUILT_IN_TASKS:
            for x in (".xls", ".txt", ".csv"):
                if x not in spec["extensions"]:
                    spec["extensions"].append(x)
    return cfg, added


def load_config():
    """Projects and tasks for the dropdowns. In the .exe they come from inside the .exe
    (nothing to see or edit next to it); from source, config.json in this folder is used."""
    if _bundled is not None:
        return _complete_config(json.loads(json.dumps(_bundled.CONFIG)))[0]
    if not os.path.exists(CONFIG_PATH):
        with open(CONFIG_PATH, "w", encoding="utf-8") as f:
            json.dump(DEFAULT_CONFIG, f, indent=2)
        return json.loads(json.dumps(DEFAULT_CONFIG))
    try:
        with open(CONFIG_PATH, "r", encoding="utf-8") as f:
            cfg = json.load(f)
    except Exception:
        return json.loads(json.dumps(DEFAULT_CONFIG))
    cfg, added = _complete_config(cfg)
    if added:
        try:
            with open(CONFIG_PATH, "w", encoding="utf-8") as f:
                json.dump(cfg, f, indent=2)
        except OSError:
            pass
    return cfg


SHARED = {"folder": "", "root": None, "ok": None, "error": "", "last": "", "pending": set(), "busy": False}
SHARED_LOCK = threading.Lock()
MIRROR_SKIP_DIRS = {"Output"}            # generated files stay on this computer only


def use_shared_folder(cfg):
    r"""With "shared_folder": {"use": true, "path": ...} in the config, the app keeps working in
    its local Projects folder as always, and also keeps a copy of every project's trackers,
    saved settings and project details in the shared folder, under this computer's name:
    <path>\<computer>\Projects\<project>. The copy is made in the background after each
    change; if the folder can't be reached, the app carries on locally and copies later."""
    shared = cfg.get("shared_folder") or {}
    path = os.path.expandvars(str(shared.get("path") or "").strip())
    if not shared.get("use") or not path:
        SHARED.update(folder="", root=None)
        return
    SHARED.update(folder=path, root=os.path.join(path, socket.gethostname(), "Projects"))
    mirror_later()


def mirror_later():
    """Marks every project to be copied to the shared folder and starts the copy if it isn't
    already running. Only files that changed are copied."""
    if not SHARED["root"]:
        return
    try:
        names = [n for n in os.listdir(PROJECTS_ROOT) if os.path.isdir(os.path.join(PROJECTS_ROOT, n))]
    except OSError:
        names = []
    with SHARED_LOCK:
        SHARED["pending"].update(names)
        if SHARED["busy"]:
            return
        SHARED["busy"] = True
    threading.Thread(target=_mirror, daemon=True).start()


def _copy_project(src, dst):
    for root, dirs, files in os.walk(src):
        rel = os.path.relpath(root, src)
        if rel == ".":
            dirs[:] = [d for d in dirs if d not in MIRROR_SKIP_DIRS]
        target = dst if rel == "." else os.path.join(dst, rel)
        os.makedirs(target, exist_ok=True)
        for name in files:
            if name == LOCK_NAME or name.endswith(".lock"):
                continue
            a, b = os.path.join(root, name), os.path.join(target, name)
            st = os.stat(a)
            try:
                bt = os.stat(b)
                if bt.st_size == st.st_size and int(bt.st_mtime) == int(st.st_mtime):
                    continue
            except OSError:
                pass
            shutil.copy2(a, b)


def _mirror():
    while True:
        with SHARED_LOCK:
            if not SHARED["pending"] or not SHARED["root"]:
                SHARED["busy"] = False
                return
            todo = sorted(SHARED["pending"])
            SHARED["pending"].clear()
        try:
            if not os.path.isdir(SHARED["folder"]):
                raise OSError(f"{SHARED['folder']} can't be reached")
            for project in todo:
                src = os.path.join(PROJECTS_ROOT, project)
                if os.path.isdir(src):
                    _copy_project(src, os.path.join(SHARED["root"], project))
            SHARED.update(ok=True, error="", last=time.strftime("%d/%m/%Y %H:%M"))
        except OSError as e:
            LOG.warning("copy to the shared folder failed: %s", e)
            with SHARED_LOCK:
                SHARED["pending"].update(todo)
                SHARED["busy"] = False
            SHARED.update(ok=False, error=str(e))
            return


def shared_status():
    if not SHARED["root"]:
        return {"on": False}
    return {"on": True, "folder": SHARED["root"], "ok": SHARED["ok"], "error": SHARED["error"], "last": SHARED["last"]}


def who():
    """The Windows user and computer, written into each tracker line."""
    user = os.environ.get("USERNAME") or os.environ.get("USER") or ""
    return f"{user} on {socket.gethostname()}" if user else socket.gethostname()


def slug(text):
    return re.sub(r"[^A-Za-z0-9_]+", "_", str(text)).strip("_") or "default"


def custom_projects():
    """Projects made with 'Create a project': folders in Projects\\ that hold a project.json."""
    try:
        names = [n for n in os.listdir(PROJECTS_ROOT)
                 if os.path.isfile(os.path.join(PROJECTS_ROOT, n, PROJECT_FILE))]
    except OSError:
        return []
    builtin = {b.lower() for b in load_config()["projects"]}
    return sorted((n for n in names if n.lower() not in builtin), key=str.lower)


OWN_PROJECT_EXTRA = (be.ANY_FILE,)


def free_builtin():
    """Built-in projects without fixed rules (BPH): {name: [file types]}."""
    return {k: [str(x).lower() for x in v] for k, v in (load_config().get("free_projects") or {}).items()}


def is_custom(project):
    """True for projects without fixed rules: the ones made with Create a project, and BPH."""
    return project in free_builtin() or project in custom_projects()


def allowed_types(project, task):
    """The file types step 3 offers for this project and task."""
    free = free_builtin()
    if project in free:
        return list(free[project])
    base = list((load_config()["tasks"].get(task) or {}).get("extensions") or [])
    return base + (list(OWN_PROJECT_EXTRA) if project in custom_projects() else [])


def all_projects():
    built_in = load_config()["projects"]
    return built_in + [p for p in custom_projects() if p.lower() not in {b.lower() for b in built_in}]


def project_dir(project):
    return os.path.join(PROJECTS_ROOT, project if is_custom(project) else be.safe_name(project))


def type_key(extension):
    """The file type a tracker folder is for: xlsx, xls, txt, csv, dat, in, or other."""
    x = str(extension or "").lower()
    if x == be.ANY_FILE:
        return "other"
    if not x.startswith(".") or os.sep in x or "/" in x:
        x = os.path.splitext(x)[1]
    return x.lstrip(".") if x in KNOWN_TYPES else "other"


def selected_type(data, fallback_path):
    """The extension chosen in step 3 (sent by the page), else the file's own."""
    x = str(data.get("extension") or "").lower()
    if x == be.ANY_FILE or x in KNOWN_TYPES:
        return x
    x = os.path.splitext(str(fallback_path))[1].lower()
    return x if x in KNOWN_TYPES else be.ANY_FILE


def tracker_dir_for(project, extension):
    return os.path.join(project_dir(project), "Tracker", "Tracker_" + type_key(extension))


def _project_meta(project):
    try:
        with open(os.path.join(PROJECTS_ROOT, project, PROJECT_FILE), encoding="utf-8") as f:
            return json.load(f)
    except (OSError, ValueError):
        return {}


def start_values(project, extension):
    """The numbers a new tracker folder starts from (and the reset setting suggests)."""
    if is_custom(project):
        meta = _project_meta(project)
        return {"fn": int(meta.get("file_start") or DEFAULT_PROJECT_START),
                "txn": int(meta.get("txn_start") or DEFAULT_PROJECT_START),
                "pfn": int(meta.get("prefix_file_start") or meta.get("file_start") or DEFAULT_PROJECT_START),
                "ptxn": int(meta.get("prefix_txn_start") or meta.get("txn_start") or DEFAULT_PROJECT_START)}
    seed = be.TXT_COUNTER_SEED if be.tracker_kind(extension) in ("txt", "csv") else be.DEFAULT_COUNTER_SEED
    return {"fn": seed, "txn": be.DEFAULT_COUNTER_SEED, "pfn": None, "ptxn": None}


def _counter_files(project, extension):
    """[(file name, key in start_values)] of a tracker folder."""
    if is_custom(project):
        return [("filename_Numbercounter.txt", "fn"), ("TxnID_columnNumberCounter.txt", "txn"),
                (be.PREFIX_FILENAME_TRACKER, "pfn"), (be.PREFIX_TXNID_TRACKER, "ptxn")]
    kind = be.tracker_kind(extension)
    if kind == "txt":
        return [(be.TXT_FILENAME_TRACKER, "fn"), (be.TXT_TXNID_TRACKER, "txn")]
    if kind == "csv":
        return [(be.CSV_FILENAME_TRACKER, "fn"), (be.CSV_TXNID_TRACKER, "txn")]
    return [("filename_Numbercounter.txt", "fn"), ("TxnID_columnNumberCounter.txt", "txn")]


def ensure_tracker(project, extension):
    """Projects\\<project>\\Tracker\\Tracker_<type>, made on first use. Counters already in use
    carry on from where they are: Netpay's from Tracker\\Netpay (before engine 18), your own
    projects' from their shared Tracker\\ files (engines 12-17), else the starting numbers."""
    tdir = tracker_dir_for(project, extension)
    if os.path.isdir(tdir) and os.listdir(tdir):
        if not is_custom(project):
            share_txn_counter(project, tdir)
        return tdir
    os.makedirs(tdir, exist_ok=True)
    custom = is_custom(project)
    old_dir = os.path.join(PROJECTS_ROOT, project, "Tracker") if custom else os.path.join(OLD_TRACKER_ROOT, slug(project))
    starts = start_values(project, extension)
    for fname, key in _counter_files(project, extension):
        old = os.path.join(old_dir, fname)
        value = starts[key]
        if os.path.isfile(old):
            try:
                value = be.Tracker._read(old)
            except be.TrackerError:
                pass
        be.Tracker._write(os.path.join(tdir, fname), value)
    if custom:
        with open(os.path.join(tdir, be.ONE_TRACKER_MARK), "w", encoding="utf-8") as f:
            f.write("Counters of your own project for this file type. Numbers at the start of a value or "
                    "file name come from the prefix counters.\n")
    else:
        share_txn_counter(project, tdir)
    return tdir


TXN_TEXTS_FILE = "TxnID_counters_by_text.json"


def txn_text(u):
    """Netpay: the text in front of the TxnID number, exactly as it appears in the files."""
    if u.get("txt"):
        return str(u.get("prefix") or "") if u.get("type") == "txn" and str(u.get("prefix") or "").strip() else None
    logic = u.get("logic") or {}
    if logic.get("mode") == be.MODE_TXN and str(logic.get("txn_prefix") or "").strip():
        return be.txn_prefix_of({**logic, "txn_prefix": str(logic["txn_prefix"]).strip()})
    return None


def new_text_hint(errors, custom):
    """Netpay: when a TxnID text has run out, the way on is a new text."""
    if custom:
        return errors
    return [e + f" Use a new TxnID text: it starts again at {be.DEFAULT_COUNTER_SEED:,}." if "TxnIDs but only" in e else e
            for e in errors]


def batch_texts(updates):
    return sorted({t for t in (txn_text(u) for u in updates or []) if t})


def _texts_path(project):
    return os.path.join(project_dir(project), "Tracker", TXN_TEXTS_FILE)


NAME_TEXTS_FILE = "Filename_counters_by_text.json"
SCAN_SECONDS = 20
SCAN_FILES = 20000
SCAN_TYPES = (".xlsx", ".xls", ".txt", ".csv", ".dat", ".in")


def tkey(text):
    """Counters don't depend on upper/lower case: ABC_ and abc_ are one text."""
    return str(text).lower()


def _read_json(path):
    try:
        with open(path, encoding="utf-8") as f:
            data = json.load(f)
        return data if isinstance(data, dict) else None
    except (OSError, ValueError):
        return None


def _write_json(path, data):
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with open(path + ".tmp", "w", encoding="utf-8") as f:
        json.dump(data, f, indent=2, ensure_ascii=False)
    os.replace(path + ".tmp", path)


def _lowest_keys(pairs):
    out = {}
    for k, v in pairs:
        try:
            v = int(v)
        except (TypeError, ValueError):
            continue
        k = tkey(k)
        out[k] = min(v, out.get(k, v))
    return out


def load_txn_texts(project):
    """{TxnID text (lower case): next number}. Made the first time from what is known: every TxnID
    text already used carries on from the shared counter; other texts are checked against earlier
    files when they are first used."""
    data = _read_json(_texts_path(project))
    if data is not None:
        return _lowest_keys(data.items())
    try:
        current = be.Tracker._read(shared_txn_path(project))
    except be.TrackerError:
        current = None
    known = set()
    for typ, entry in load_used(project).items():
        for t in (entry or {}).get("txnids") or []:
            t = str(t)
            if t.strip():
                known.add(t if typ in ("txt", "csv", "dat", "in") else be.txn_prefix_of({"txn_prefix": t.strip()}))
    for e in read_history():
        if e.get("project") == project:
            known.update(batch_texts(((e.get("inputs") or {}).get("updates")) or []))
    data = _lowest_keys((t, current) for t in known) if current is not None else {}
    save_txn_texts(project, data)
    return data


def save_txn_texts(project, data):
    _write_json(_texts_path(project), data)


def _names_path(project):
    return os.path.join(project_dir(project), "Tracker", NAME_TEXTS_FILE)


def name_text(naming):
    """Netpay: the file name in front of the file number, e.g. Filename1_."""
    return be.naming_spec(naming)["name"]


def _type_fn_file(project, ext):
    for fname, key in _counter_files(project, ext):
        if key == "fn":
            return os.path.join(tracker_dir_for(project, ext), fname)
    return None


def _type_dirs(project):
    root = os.path.join(project_dir(project), "Tracker")
    try:
        names = sorted(os.listdir(root))
    except OSError:
        return []
    return [("." + n[len("Tracker_"):] if n != "Tracker_other" else be.ANY_FILE) for n in names
            if n.startswith("Tracker_") and os.path.isdir(os.path.join(root, n))]


def load_name_texts(project):
    """{file type: {file name text (lower case): next file number}}. Made the first time: every name
    already used for a type carries on from that type's file counter."""
    data = _read_json(_names_path(project))
    if data is not None:
        return {str(typ): _lowest_keys((m or {}).items()) for typ, m in data.items()}
    used = load_used(project)
    hist = [e for e in read_history() if e.get("project") == project]
    data = {}
    for ext in _type_dirs(project):
        typ = type_key(ext)
        path = _type_fn_file(project, ext)
        try:
            current = be.Tracker._read(path)
        except (be.TrackerError, TypeError):
            continue
        known = {name_text(x) for x in (used.get(typ) or {}).get("names") or [] if str(x).strip("_ ")}
        for e in hist:
            if e.get("file_type") == ext:
                p = (e.get("inputs") or {}).get("naming_prefix")
                if p and str(p).strip("_ "):
                    known.add(name_text(p))
        data[typ] = _lowest_keys((n, current) for n in known)
    save_name_texts(project, data)
    return data


def save_name_texts(project, data):
    _write_json(_names_path(project), data)


def name_seed(project, ext):
    return start_values(project, ext)["fn"]


def txn_next_for(project, texts):
    """The next TxnID number for these texts: where the lowest of them got to (a new text starts at
    the beginning)."""
    data = load_txn_texts(project)
    return min((data.get(tkey(t), be.DEFAULT_COUNTER_SEED) for t in texts), default=be.DEFAULT_COUNTER_SEED)


def fn_next_for(project, ext, naming):
    data = load_name_texts(project)
    return data.get(type_key(ext), {}).get(tkey(name_text(naming)), name_seed(project, ext))


def _scan_folders(project, extra=()):
    """Where earlier files may be: the project's Output folder, the folders of earlier runs and the
    folders on the page."""
    out, seen = [], set()
    cands = [default_output_for(project)] + [str(x) for x in extra if x]
    for e in read_history():
        if e.get("project") == project:
            cands += [e.get("output_dir"), e.get("folder")]
    for c in cands:
        if not c:
            continue
        c = os.path.abspath(os.path.expanduser(str(c)))
        k = os.path.normcase(c)
        if k not in seen and os.path.isdir(c):
            seen.add(k)
            out.append(c)
    return out


def _walk_files(folders, deadline, limit):
    count = 0
    for top in folders:
        base_depth = top.rstrip(os.sep).count(os.sep)
        for d, dirs, files in os.walk(top):
            if d.count(os.sep) - base_depth >= 2:
                dirs[:] = []
            for f in files:
                if time.time() > deadline or count >= limit:
                    return
                count += 1
                yield d, f


def _file_blobs(path):
    """The bytes of a file where text values are kept (the XML parts of an .xlsx)."""
    if path.lower().endswith(".xlsx"):
        try:
            with zipfile.ZipFile(path) as z:
                for nm in z.namelist():
                    if nm.lower().endswith(".xml") and (nm.startswith("xl/worksheets/") or nm == "xl/sharedStrings.xml"):
                        yield z.read(nm)
        except (OSError, zipfile.BadZipFile, RuntimeError):
            return
        return
    try:
        if os.path.getsize(path) > 200_000_000:
            return
        with open(path, "rb") as f:
            yield f.read()
    except OSError:
        return


def scan_lowest(project, txn_texts=(), name=None, ext=None, extra=()):
    """For texts with no counter yet: the lowest number earlier files already use with that text
    ({key: lowest}), looking in the project's folders. TxnIDs are searched inside the files, file
    names in the names."""
    found, checked = {}, 0
    folders = _scan_folders(project, extra)
    if not folders:
        return found, checked
    pats = []
    for t in txn_texts:
        b = re.escape(str(t).encode("latin-1", "ignore"))
        pats.append((tkey(t), re.compile(rb"(?<![A-Za-z0-9])" + b + rb"(\d{1,15})", re.I),
                     re.compile(rb"".join(re.escape(bytes([c])) + rb"\x00" for c in str(t).encode("latin-1", "ignore"))
                                + rb"((?:\d\x00){1,15})", re.I)))
    npat = re.compile(re.escape(str(name)) + r"(\d{1,15})" + re.escape(str(ext or "")) + r"$", re.I) if name else None
    deadline = time.time() + SCAN_SECONDS
    for d, f in _walk_files(folders, deadline, SCAN_FILES):
        checked += 1
        if npat:
            m = npat.match(f)
            if m:
                k = tkey(name)
                found[k] = min(int(m.group(1)), found.get(k, int(m.group(1))))
        if pats and f.lower().endswith(SCAN_TYPES):
            for blob in _file_blobs(os.path.join(d, f)):
                for k, p1, p2 in pats:
                    for m in p1.finditer(blob):
                        v = int(m.group(1))
                        found[k] = min(v, found.get(k, v))
                    if b"\x00" in blob[:4096] or f.lower().endswith(".xls"):
                        for m in p2.finditer(blob):
                            v = int(m.group(1).replace(b"\x00", b""))
                            found[k] = min(v, found.get(k, v))
    return found, checked


def ensure_texts(project, ext, txn_texts=(), naming=None, extra=()):
    """Netpay: give every new TxnID text and file name text a counter. A text with no record is
    looked for in earlier files first; if it is found, it carries on below the lowest number found,
    else it starts at the beginning. Returns what was looked up: [{text, kind, found, next}]."""
    if is_custom(project):
        return []
    tx = load_txn_texts(project)
    nm = load_name_texts(project)
    typ = type_key(ext)
    new_t = [t for t in txn_texts if tkey(t) not in tx]
    new_n = name_text(naming) if naming and str(naming).strip("_ ") and tkey(name_text(naming)) not in nm.get(typ, {}) else None
    if not new_t and not new_n:
        return []
    found, checked = scan_lowest(project, new_t, new_n, ext if ext != be.ANY_FILE else "", extra)
    notes = []
    for t in new_t:
        low = found.get(tkey(t))
        tx[tkey(t)] = (low - 1) if low else be.DEFAULT_COUNTER_SEED
        notes.append({"text": t, "kind": "txn", "found": low, "next": tx[tkey(t)], "checked": checked})
    if new_n:
        low = found.get(tkey(new_n))
        nm.setdefault(typ, {})[tkey(new_n)] = (low - 1) if low else name_seed(project, ext)
        notes.append({"text": new_n, "kind": "name", "found": low, "next": nm[typ][tkey(new_n)], "checked": checked})
    save_txn_texts(project, tx)
    save_name_texts(project, nm)
    write_safe_counters(project)
    return notes


def write_safe_counters(project):
    """The counter files older versions of the app read get the lowest numbers in use, so even an
    older .exe started on this folder carries on below everything already made."""
    if is_custom(project):
        return
    try:
        tx = load_txn_texts(project)
        nm = load_name_texts(project)
        low_t = min(tx.values()) if tx else None
        root = os.path.join(project_dir(project), "Tracker")
        targets = []
        if low_t is not None:
            targets.append((shared_txn_path(project), low_t))
        for ext in _type_dirs(project):
            tdir = tracker_dir_for(project, ext)
            for fname, key in _counter_files(project, ext):
                if key == "txn" and low_t is not None:
                    targets.append((os.path.join(tdir, fname), low_t))
                if key == "fn" and nm.get(type_key(ext)):
                    targets.append((os.path.join(tdir, fname), min(nm[type_key(ext)].values())))
        with be._FileLock(os.path.join(root, ".tracker.lock")):
            for path, value in targets:
                try:
                    old = be.Tracker._read(path)
                except be.TrackerError:
                    old = value
                be.Tracker._write(path, min(old, value))
    except (OSError, be.TrackerError):
        LOG.error("safe counters not written: %s", traceback.format_exc())


def shared_txn_path(project):
    return os.path.join(project_dir(project), "Tracker", be.SHARED_TXN_FILE)


def share_txn_counter(project, tdir):
    """Netpay: one TxnID counter for every file type (Tracker\\TxnID_Numbercounter_all_file_types.txt),
    so a TxnID number is used once across .xlsx, .xls, .txt and .csv. File numbers stay per type.
    The first time, it starts below the lowest number any type's own counter has reached."""
    mark = os.path.join(tdir, be.SHARED_TXN_MARK)
    shared = shared_txn_path(project)
    if os.path.exists(mark) and os.path.exists(shared):
        return
    root = os.path.dirname(shared)
    with be._FileLock(os.path.join(root, ".tracker.lock")):
        if not os.path.exists(shared):
            values = []
            for name in sorted(os.listdir(root)):
                if not name.startswith("Tracker_") or not os.path.isdir(os.path.join(root, name)):
                    continue
                ext = "." + name[len("Tracker_"):] if name != "Tracker_other" else be.ANY_FILE
                for fname, key in _counter_files(project, ext):
                    path = os.path.join(root, name, fname)
                    if key == "txn" and os.path.isfile(path):
                        try:
                            values.append(be.Tracker._read(path))
                        except be.TrackerError:
                            pass
            start = min(values) if values else be.DEFAULT_COUNTER_SEED
            be.Tracker._write(shared, start)
            try:
                with open(os.path.join(root, RESET_LOG), "a", encoding="utf-8") as f:
                    f.write(f"{time.strftime('%Y-%m-%d %H:%M:%S')}  One TxnID counter for every file type from now on: "
                            f"{be.SHARED_TXN_FILE} starts at {start} (the lowest of the file types' own counters).\n")
            except OSError:
                pass
        if not os.path.exists(mark):
            with open(mark, "w", encoding="utf-8") as f:
                f.write(f"TxnIDs of this file type come from ..\\{be.SHARED_TXN_FILE}, shared by every file type, "
                        "so a TxnID number is never used twice. File numbers stay in this folder.\n")


def tracker_for(project, extension):
    tdir = ensure_tracker(project, extension)
    return be.Tracker(tdir, kind="excel" if is_custom(project) else be.tracker_kind(extension))


def default_output_for(project):
    return os.path.join(project_dir(project), "Output")


def load_used(project):
    try:
        with open(os.path.join(project_dir(project), "Tracker", USED_TEXTS_FILE), encoding="utf-8") as f:
            data = json.load(f)
        return data if isinstance(data, dict) else {}
    except (OSError, ValueError):
        return {}


def remember_used(project, extension, naming, updates):
    """Keeps the file names and TxnID texts used for each file type, so the page can warn when
    one is reused for another type (Netpay doesn't allow repeated TxnIDs across types)."""
    spec = be.naming_spec(naming)
    names = [spec["name"]] if spec["name"].strip("_ ") else []
    txns = []
    for u in updates or []:
        logic = u.get("logic") or {}
        if logic.get("mode") == be.MODE_TXN and str(logic.get("txn_prefix") or "").strip():
            txns.append(str(logic["txn_prefix"]))
        if u.get("txt") and u.get("type") == "txn" and str(u.get("prefix") or "").strip():
            txns.append(str(u["prefix"]))
    if not names and not txns:
        return
    data = load_used(project)
    entry = data.setdefault(type_key(extension), {"names": [], "txnids": []})
    for key, items in (("names", names), ("txnids", txns)):
        for it in items:
            if it in entry[key]:
                entry[key].remove(it)
            entry[key].insert(0, it)
        del entry[key][20:]
    path = os.path.join(project_dir(project), "Tracker", USED_TEXTS_FILE)
    try:
        os.makedirs(os.path.dirname(path), exist_ok=True)
        with open(path + ".tmp", "w", encoding="utf-8") as f:
            json.dump(data, f, indent=2, ensure_ascii=False)
        os.replace(path + ".tmp", path)
    except OSError:
        pass


def reset_counters(project, extension, everything, values):
    """Sets the counters of one file type (or every file type of the project) to new numbers,
    and writes what changed to Tracker\\reset_log.txt."""
    clean = {}
    for key in ("fn", "txn", "pfn", "ptxn"):
        if values.get(key) in (None, ""):
            continue
        try:
            v = int(values[key])
        except (TypeError, ValueError):
            raise ValueError("The new numbers must be whole numbers.")
        if v < be.LOWEST_ALLOWED_NUMBER:
            raise ValueError(f"The new numbers must be {be.LOWEST_ALLOWED_NUMBER} or more.")
        clean[key] = v
    if not clean:
        raise ValueError("Type at least one new number.")
    root = os.path.join(project_dir(project), "Tracker")
    if everything:
        exts = [n[len("Tracker_"):] for n in sorted(os.listdir(root)) if n.startswith("Tracker_")] if os.path.isdir(root) else []
        exts = [("." + e) if e != "other" else be.ANY_FILE for e in exts] or [extension]
    else:
        exts = [extension]
    lines = []
    if not is_custom(project) and "txn" in clean:
        texts = [str(t) for t in (values.get("texts") or []) if str(t).strip()]
        if not texts:
            raise ValueError("Type the TxnID text in step 6 first; its counter is the one that is reset.")
        ensure_tracker(project, exts[0])
        with be._FileLock(os.path.join(root, ".tracker.lock")):
            data = load_txn_texts(project)
            for t in texts:
                lines.append(f"{time.strftime('%Y-%m-%d %H:%M:%S')}  TxnID counter for {t}: "
                             f"{data.get(tkey(t), 'new')} -> {clean['txn']}")
                data[tkey(t)] = clean["txn"]
            save_txn_texts(project, data)
    if not is_custom(project) and "fn" in clean:
        nm_text = str(values.get("name_text") or "").strip()
        if not nm_text.strip("_ "):
            raise ValueError("Type the file name (naming prefix) first; its file number counter is the one that is reset.")
        data = load_name_texts(project)
        k = tkey(name_text(nm_text))
        for ext in exts:
            ensure_tracker(project, ext)
            m = data.setdefault(type_key(ext), {})
            lines.append(f"{time.strftime('%Y-%m-%d %H:%M:%S')}  File number counter for {name_text(nm_text)} "
                         f"({type_key(ext)}): {m.get(k, 'new')} -> {clean['fn']}")
            m[k] = clean["fn"]
        save_name_texts(project, data)
    for ext in exts:
        tdir = ensure_tracker(project, ext)
        with be._FileLock(os.path.join(root if not is_custom(project) else tdir, ".tracker.lock")):
            for fname, key in _counter_files(project, ext):
                if key not in clean or (key in ("txn", "fn") and not is_custom(project)):
                    continue
                path = os.path.join(tdir, fname)
                try:
                    old = be.Tracker._read(path)
                except be.TrackerError:
                    old = "?"
                be.Tracker._write(path, clean[key])
                lines.append(f"{time.strftime('%Y-%m-%d %H:%M:%S')}  Tracker_{type_key(ext)}\\{fname}: {old} -> {clean[key]}")
    if everything and is_custom(project):
        meta_path = os.path.join(PROJECTS_ROOT, project, PROJECT_FILE)
        meta = _project_meta(project)
        for key, mk in (("fn", "file_start"), ("txn", "txn_start"), ("pfn", "prefix_file_start"), ("ptxn", "prefix_txn_start")):
            if key in clean:
                meta[mk] = clean[key]
        with open(meta_path, "w", encoding="utf-8") as f:
            json.dump(meta, f, indent=2, ensure_ascii=False)
    os.makedirs(root, exist_ok=True)
    with open(os.path.join(root, RESET_LOG), "a", encoding="utf-8") as f:
        f.write("\n".join(lines) + "\n")
    return len(exts)


def create_project(name, file_start, txn_start, p_file_start=None, p_txn_start=None):
    if not name.strip():
        raise ValueError("Type a name for the project.")
    name = be.safe_name(name)
    folder = os.path.join(PROJECTS_ROOT, name)
    if (name.lower() not in {p.lower() for p in all_projects()} and os.path.isfile(os.path.join(folder, REMOVED_FILE))
            and not os.path.exists(os.path.join(folder, PROJECT_FILE))):
        os.replace(os.path.join(folder, REMOVED_FILE), os.path.join(folder, PROJECT_FILE))
        return folder
    if name.lower() in {p.lower() for p in all_projects()} or os.path.exists(os.path.join(PROJECTS_ROOT, name)):
        raise ValueError(f"A project called {name} already exists.")
    p_file_start = file_start if p_file_start is None else p_file_start
    p_txn_start = txn_start if p_txn_start is None else p_txn_start
    for label, v in (("First file number", file_start), ("First TxnID number", txn_start),
                     ("First prefix file number", p_file_start), ("First prefix number", p_txn_start)):
        if not isinstance(v, int) or v < be.LOWEST_ALLOWED_NUMBER:
            raise ValueError(f"{label} must be a whole number from {be.LOWEST_ALLOWED_NUMBER}.")
    folder = os.path.join(PROJECTS_ROOT, name)
    os.makedirs(os.path.join(folder, "Tracker"))
    os.makedirs(os.path.join(folder, "Output"), exist_ok=True)
    with open(os.path.join(folder, PROJECT_FILE), "w", encoding="utf-8") as f:
        json.dump({"name": name, "created": time.strftime("%Y-%m-%d %H:%M:%S"),
                   "file_start": file_start, "txn_start": txn_start,
                   "prefix_file_start": p_file_start, "prefix_txn_start": p_txn_start}, f, indent=2,
                  ensure_ascii=False)
    return folder


REMOVED_FILE = "project.removed.json"


def removed_projects():
    """Projects taken out of the list whose folders are still there."""
    try:
        names = [n for n in os.listdir(PROJECTS_ROOT)
                 if os.path.isfile(os.path.join(PROJECTS_ROOT, n, REMOVED_FILE))
                 and not os.path.isfile(os.path.join(PROJECTS_ROOT, n, PROJECT_FILE))]
    except OSError:
        return []
    return sorted(names, key=str.lower)


def restore_project(name):
    folder = os.path.join(PROJECTS_ROOT, name)
    if name not in removed_projects():
        raise ValueError("That project can't be restored: its folder is gone.")
    if name.lower() in {p.lower() for p in all_projects()}:
        raise ValueError(f"A project called {name} already exists.")
    os.replace(os.path.join(folder, REMOVED_FILE), os.path.join(folder, PROJECT_FILE))
    return folder


def recycle_bin_ok(path):
    """True when Windows can put this folder in the Recycle Bin (not on a network drive)."""
    if os.name != "nt":
        return True
    full = os.path.abspath(path)
    if full.startswith("\\\\"):
        return False
    try:
        import ctypes
        return ctypes.windll.kernel32.GetDriveTypeW(os.path.splitdrive(full)[0] + "\\") == 3
    except Exception:
        return False


def open_files(folder, limit=5):
    """Files in the folder that another program has open (Windows), so nothing is deleted halfway."""
    if os.name != "nt":
        return []
    import ctypes
    from ctypes import wintypes
    k32 = ctypes.WinDLL("kernel32", use_last_error=True)
    k32.CreateFileW.restype = wintypes.HANDLE
    k32.CreateFileW.argtypes = [wintypes.LPCWSTR, wintypes.DWORD, wintypes.DWORD, wintypes.LPVOID,
                                wintypes.DWORD, wintypes.DWORD, wintypes.HANDLE]
    k32.CloseHandle.argtypes = [wintypes.HANDLE]
    bad = wintypes.HANDLE(-1).value
    found = []
    for root, _dirs, files in os.walk(folder):
        for fn in files:
            path = os.path.join(root, fn)
            h = k32.CreateFileW(path, 0x80000000, 0, None, 3, 0x80, None)
            if h == bad:
                if ctypes.get_last_error() in (32, 33):
                    found.append(os.path.relpath(path, folder))
                    if len(found) >= limit:
                        return found
            else:
                k32.CloseHandle(h)
    return found


def to_recycle_bin(folder):
    """Moves the folder to the Recycle Bin. Elsewhere than Windows it goes to a Recycle Bin folder
    next to Projects."""
    if os.name != "nt":
        bin_dir = os.path.join(os.path.dirname(PROJECTS_ROOT), "Recycle Bin")
        os.makedirs(bin_dir, exist_ok=True)
        shutil.move(folder, os.path.join(bin_dir, f"{os.path.basename(folder)} {time.strftime('%Y%m%d-%H%M%S')}"))
        return
    import ctypes
    from ctypes import wintypes

    class SHFILEOPSTRUCTW(ctypes.Structure):
        _fields_ = [("hwnd", wintypes.HWND), ("wFunc", wintypes.UINT), ("pFrom", wintypes.LPCWSTR),
                    ("pTo", wintypes.LPCWSTR), ("fFlags", ctypes.c_ushort), ("fAnyOperationsAborted", wintypes.BOOL),
                    ("hNameMappings", wintypes.LPVOID), ("lpszProgressTitle", wintypes.LPCWSTR)]
    op = SHFILEOPSTRUCTW(None, 3, os.path.abspath(folder) + "\0", None, 0x0040 | 0x0010 | 0x0004 | 0x0400, False, None, None)
    rc = ctypes.windll.shell32.SHFileOperationW(ctypes.byref(op))
    if rc or op.fAnyOperationsAborted or os.path.exists(folder):
        raise OSError(f"Windows couldn't move the folder to the Recycle Bin (code {rc}). Close any program or File Explorer window using it and try again.")


def delete_project(project, delete_folder):
    """Takes one of your own projects out of the app. With delete_folder its whole folder
    (trackers, setups and its Output folder) goes to the Recycle Bin; without, the folder stays
    and the project is listed under Removed projects."""
    if project in free_builtin() or not is_custom(project):
        raise ValueError("Only projects you created can be deleted.")
    folder = os.path.realpath(project_dir(project))
    root = os.path.realpath(PROJECTS_ROOT)
    if os.path.dirname(folder) != root:
        raise ValueError("This project's folder isn't inside the Projects folder, so it isn't deleted.")
    lock = os.path.join(folder, "Tracker", LOCK_NAME)
    if os.path.exists(lock) and time.time() - os.path.getmtime(lock) < LOCK_STALE:
        raise ValueError("A batch for this project is running. Wait for it to finish, then delete the project.")
    if delete_folder:
        busy = open_files(folder)
        if busy:
            names = ", ".join(busy[:-1]) + (" and " if len(busy) > 1 else "") + busy[-1]
            raise ValueError(f"{names} {'is' if len(busy) == 1 else 'are'} open in another program. Close "
                             f"{'it' if len(busy) == 1 else 'them'} and try again. Nothing was deleted.")
        to_recycle_bin(folder)
    else:
        os.replace(os.path.join(folder, PROJECT_FILE), os.path.join(folder, REMOVED_FILE))
    return folder


def setups_path(project):
    return os.path.join(PROJECTS_ROOT, project, "setups.json")


def load_setups(project):
    try:
        with open(setups_path(project), encoding="utf-8") as f:
            data = json.load(f)
        return data if isinstance(data, dict) else {}
    except (OSError, ValueError):
        return {}


def save_setups(project, data):
    tmp = setups_path(project) + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(data, f, indent=2)
    os.replace(tmp, setups_path(project))


def preview_tracker(project, extension):
    """A throwaway copy of the project's tracker, so a preview uses the next numbers without
    taking them."""
    trk = tracker_for(project, extension)
    fn_next, txn_next = trk.peek()
    pfn_next, ptxn_next = trk.peek_prefix()
    tdir = tempfile.mkdtemp(prefix="bulkgen_preview_trk_")
    be.Tracker._write(os.path.join(tdir, "filename_Numbercounter.txt"), fn_next)
    be.Tracker._write(os.path.join(tdir, "TxnID_columnNumberCounter.txt"), txn_next)
    be.Tracker._write(os.path.join(tdir, be.PREFIX_FILENAME_TRACKER), pfn_next)
    be.Tracker._write(os.path.join(tdir, be.PREFIX_TXNID_TRACKER), ptxn_next)
    with open(os.path.join(tdir, be.ONE_TRACKER_MARK), "w") as f:
        f.write("preview")
    return tdir


def run_preview(kind, payload):
    out_dir = tempfile.mkdtemp(prefix="bulkgen_preview_out_")
    tdir = preview_tracker(payload["project"], payload["extension"])
    try:
        if kind == "update":
            src = os.path.join(payload["folder"], payload["names"][0])
            summary = be.run_update(folder=payload["folder"], file_names=payload["names"][:1], what=payload["what"],
                                    naming_prefix=payload["naming_prefix"], updates=payload["updates"],
                                    tracker_dir=tdir, save_mode=be.SAVE_COPIES, output_dir=out_dir, parallel=False,
                                    replaces=payload.get("replaces"), name_replaces=payload.get("name_replaces"))
            if summary["failed"]:
                raise be.TemplateError(summary["failed"][0]["error"])
        else:
            src = payload["template_path"]
            summary = be.run_batch(template_path=src, n_files=1, naming_prefix=payload["naming_prefix"],
                                   updates=payload["updates"], output_dir=out_dir, tracker_dir=tdir, parallel=False)
        out = summary["files"][0]
        changing = kind != "update" or payload["what"] in (be.WHAT_DATA, be.WHAT_BOTH)
        return {"name": os.path.relpath(out, out_dir), "size_before": os.path.getsize(src),
                "size_after": os.path.getsize(out),
                "changes": be.preview_changes(src, out, payload["updates"]) if changing else []}
    finally:
        shutil.rmtree(out_dir, ignore_errors=True)
        shutil.rmtree(tdir, ignore_errors=True)


def resolve_sources(updates):
    """Your own projects: a rule set to "Same numbers as" another rule gets that rule's Start/End
    numbers and a link to it, so it writes the same number row by row."""
    out = [dict(u, logic=dict(u["logic"])) if isinstance(u.get("logic"), dict) else dict(u) for u in updates or []]

    def where(u):
        return u if u.get("txt") else u.setdefault("logic", {})

    for u in out:
        src = str(where(u).get("source") or "new")
        if not src.startswith("rule:"):
            continue
        seen, j = set(), None
        while src.startswith("rule:"):
            try:
                j = int(src[5:])
            except ValueError:
                j = None
                break
            if j in seen or not 0 <= j < len(out):
                j = None
                break
            seen.add(j)
            src = str(where(out[j]).get("source") or "new")
        if j is None or src != "new" or not where(out[j]).get("range"):
            where(u)["source"] = "new"
            continue
        where(u)["range"] = dict(where(out[j])["range"])
        where(u)["link"] = j
        if not str(where(u).get("pad") or "").strip():
            where(u)["pad"] = where(out[j]).get("pad") or ""
    return out


def free_updates(updates, custom):
    """Your own projects have no fixed rules; Netpay keeps its rules. Decided here, not by the page."""
    out = []
    if custom:
        updates = resolve_sources(updates)
    for u in updates or []:
        u = dict(u)
        if u.get("txt"):
            u["free"] = bool(custom)
        elif isinstance(u.get("logic"), dict):
            u["logic"] = {**u["logic"], "free": bool(custom)}
        if not custom:
            u.pop("range", None)
            if isinstance(u.get("logic"), dict):
                u["logic"].pop("range", None)
        out.append(be.number_position(u) if custom else u)
    return out


RANGES_FILE = "number_ranges.json"
DAY_PREFIX = "Tracker_"
NUM_MARK = "#"
_NUM_RE = re.compile(r"(?<!\{)\{[np](?::\d+)?\}(?!\})")
_FILE_RE = re.compile(r"(?<!\{)\{file(?::\d+)?\}(?!\})")


def range_key(u, extension):
    """Where a rule writes, for the log."""
    if u.get("txt"):
        like = u.get("like")
        if isinstance(like, dict):
            return f"Lines like {str(like.get('before') or '').strip()}…{str(like.get('after') or '').strip()}"
        if str(extension).lower() == ".csv":
            return f"Column {u.get('col_from')}, rows {u.get('line_from')}-{u.get('line_to')}"
        return f"Lines {u.get('line_from')}-{u.get('line_to')}, columns {u.get('col_from')}-{u.get('col_to')}"
    return f"Column {str(u.get('col') or '').strip().upper()}, rows {u.get('start')}-{u.get('end')}"


def _unbrace(text):
    return str(text).replace("{{", "{").replace("}}", "}")


def _shape(pattern, file_mark=False):
    """A pattern as its values look on the day: # for the number, today's date filled in."""
    try:
        parts = be.pat.parse(pattern)
    except Exception:
        return _unbrace(_NUM_RE.sub(NUM_MARK, str(pattern))), False
    out, has_file = [], False
    for kind, arg in parts:
        if kind == "lit":
            out.append(arg)
        elif kind in ("n", "p"):
            out.append(NUM_MARK)
        elif kind == "date":
            out.append(be.pat.format_date(arg))
        elif kind == "file" and file_mark:
            out.append(NUM_MARK)
            has_file = True
        else:
            out.append("{" + kind + "}")
    return "".join(out), has_file


def _pad_int(v):
    try:
        return max(0, min(30, int(str(v or "0").strip() or 0)))
    except ValueError:
        return 0


def value_key(u):
    """Numbers inside the files are one series when the text, where the number goes, the padding
    and the separator are all the same: "data:REF-#|6" (# = the number, 6 = padded to 6 digits)."""
    where = u if u.get("txt") else (u.get("logic") or {})
    sep, pad = str(where.get("sep") or ""), _pad_int(where.get("pad"))
    if u.get("txt"):
        if u.get("type") == "txn":
            text = str(u.get("prefix") or "")
            shape = NUM_MARK + sep + text if u.get("number_at") == "start" else text + sep + NUM_MARK
        else:
            shape = _shape(str(u.get("value") or ""))[0]
    elif where.get("mode") == be.MODE_TXN:
        text = str(where.get("txn_prefix") or "")
        shape = NUM_MARK + sep + text if where.get("number_at") == "start" else text + sep + NUM_MARK
    else:
        shape = _shape(str(where.get("pattern") or ""))[0]
    return f"data:{shape}|{pad}"


def name_key(naming):
    """File names are one series when the name, where the number goes, the padding and the
    separator are all the same: "name:Pay_#|3"."""
    name, sep, pad = str(naming.get("name") or ""), str(naming.get("sep") or ""), _pad_int(naming.get("pad"))
    if naming.get("number") == "format":
        body, has_file = _shape(name, file_mark=True)
        shape = body if has_file else body + NUM_MARK
    else:
        text = _unbrace(name)
        shape = NUM_MARK + sep + text if naming.get("number") == "prefix" else text + sep + NUM_MARK
    return f"name:{shape}|{pad}"


def range_info(payload_updates, naming, extension, renaming=True):
    """What the tracker line says about each numbered rule and the file names."""
    def between(sep):
        return "nothing" if not sep else "space" if sep == " " else f'"{sep}"'
    out = {}
    if isinstance(naming, dict) and naming.get("range") and renaming and naming.get("mode") != "same":
        num = naming.get("number")
        out["name"] = {"label": "File name", "text": str(naming.get("name") or ""),
                       "position": "own format" if num == "format" else "before the name" if num == "prefix" else "after the name",
                       "pad": _pad_int(naming.get("pad")), "between": "nothing" if num == "format" else between(str(naming.get("sep") or ""))}
    for i, u in enumerate(payload_updates or []):
        where = u if u.get("txt") else (u.get("logic") or {})
        src = str(where.get("source") or "new")
        if not ((where.get("range") and src == "new") or src.startswith("rule:")):
            continue
        affix = u.get("type") == "txn" if u.get("txt") else where.get("mode") == be.MODE_TXN
        at_start = (u.get("number_at") if u.get("txt") else where.get("number_at")) == "start"
        text = (u.get("prefix") if u.get("txt") else where.get("txn_prefix")) if affix else (u.get("value") if u.get("txt") else where.get("pattern"))
        out[str(i)] = {"label": "In", "where": range_key(u, extension), "text": str(text or ""),
                       "position": ("before the text" if at_start else "after the text") if affix else "own format",
                       "pad": _pad_int(where.get("pad")), "between": between(str(where.get("sep") or "")) if affix else "nothing"}
    return out


def _day_dirs(tdir):
    try:
        names = sorted(os.listdir(tdir))
    except OSError:
        return []
    return [os.path.join(tdir, n) for n in names
            if n.startswith(DAY_PREFIX) and os.path.isdir(os.path.join(tdir, n))]


_LINE_RE = re.compile(r"^From (\d+) to (\d+) \| ([0-9-]+ [0-9:]+)(?: \| (.*?))?(?: \| for: (.*))?$")
_COL_RE = re.compile(r"^Column ([A-Za-z]+|\d+),")
_TXTCOL_RE = re.compile(r"^Lines \d+-\d+, columns (\d+-\d+)$")


def column_id(where):
    """The column a log line's numbers were written to (xlsx/xls letter, csv number, text columns);
    None for file names."""
    m = _COL_RE.match(where or "")
    if m:
        return "col:" + m.group(1).upper()
    m = _TXTCOL_RE.match(where or "")
    if m:
        return "cols:" + m.group(1)
    return "like:" + where[len("Lines like "):] if (where or "").startswith("Lines like ") else None


TRACKER_TXT = "tracker.txt"
_NEW_RE = re.compile(r"Numbers: (\d+) to (\d+) \| Date: (\d\d)/(\d\d)/(\d{4}) \| Time: (\d\d:\d\d:\d\d)([^|]*)")


def _field(line, name):
    m = re.search(rf"(?:^|\| ){re.escape(name)}: (.*?)(?= \| [A-Z][A-Za-z ]*: |$)", line)
    return m.group(1).strip() if m else ""


def _read_logs(tdir):
    """Every line of the dated tracker folders: [{key, first, last, stamp, where, info}].
    Reads tracker.txt (one line per batch) and the older one-file-per-value logs."""
    out = []
    for d in _day_dirs(tdir):
        try:
            files = sorted(os.listdir(d))
        except OSError:
            continue
        for fn in files:
            if not fn.lower().endswith(".txt"):
                continue
            try:
                with open(os.path.join(d, fn), encoding="utf-8") as f:
                    lines = f.read().splitlines()
            except (OSError, UnicodeDecodeError):
                continue
            if fn == TRACKER_TXT:
                for line in lines:
                    m = _NEW_RE.search(line)
                    if not m or " | Key: " not in line:
                        continue
                    key = line.rsplit(" | Key: ", 1)[1].strip()
                    dd, mm, yyyy = m.group(3), m.group(4), m.group(5)
                    info = {"project": _field(line, "Project"), "type": _field(line, "Type"), "files": _field(line, "Files"),
                            "date": f"{dd}/{mm}/{yyyy}", "time": (m.group(6) + m.group(7)).strip(), "by": _field(line, "By")}
                    out.append({"key": key, "first": int(m.group(1)), "last": int(m.group(2)),
                                "stamp": f"{yyyy}-{mm}-{dd} {m.group(6)}", "where": _field(line, "In") or "File names", "info": info})
                continue
            if not lines or not lines[0].startswith("Numbers for: "):
                continue
            head = lines[0][len("Numbers for: "):]
            for line in lines[1:]:
                m = _LINE_RE.match(line.strip())
                if m:
                    old = m.group(5) or head
                    key = ("name:" + old[len("File name: "):] if old.startswith("File name: ") else "data:" + old) + "|0"
                    out.append({"key": key, "first": int(m.group(1)), "last": int(m.group(2)), "stamp": m.group(3),
                                "where": m.group(4) or "", "info": {"date": m.group(3)[8:10] + "/" + m.group(3)[5:7] + "/" + m.group(3)[:4],
                                                                     "time": m.group(3)[11:], "project": "", "type": "", "files": ""}})
    out.sort(key=lambda e: e["stamp"])
    return out


def load_ranges_all(tdir):
    """The number series the page checks against, one per key. File names count within this file
    type; numbers inside the files count across all the project's file types."""
    try:
        with open(os.path.join(tdir, RANGES_FILE), encoding="utf-8") as f:
            saved = json.load(f)
        saved = saved if isinstance(saved, dict) else {}
    except (OSError, ValueError):
        saved = {}
    parent, own = os.path.dirname(tdir), os.path.basename(tdir)
    try:
        types = sorted(n for n in os.listdir(parent) if n.startswith(DAY_PREFIX) and os.path.isdir(os.path.join(parent, n)))
    except OSError:
        types = [own]
    series = {}
    for name in types:
        mine = name == own
        for e in _read_logs(os.path.join(parent, name)):
            if not mine and not e["key"].startswith("data:"):
                continue
            series.setdefault(e["key"], []).append(e)
    out = []
    for key, g in series.items():
        g.sort(key=lambda e: e["stamp"])
        last = g[-1]
        info = saved.get(key)
        step = -1 if (info and int(info.get("end", 0)) < int(info.get("start", 0))) or last["last"] < last["first"] else 1
        lo, hi = min(min(e["first"], e["last"]) for e in g), max(max(e["first"], e["last"]) for e in g)
        nxt = hi + 1 if step > 0 else lo - 1
        end = int(info["end"]) if info and "end" in info else None
        if end is not None and ((step > 0 and nxt > end) or (step < 0 and nxt < end)):
            nxt = None
        if nxt is not None and nxt < 0:
            nxt = None
        out.append({"keys": [key], "cols": [], "next": nxt, "end": end, "step": step,
                    "history": [[min(e["first"], e["last"]), max(e["first"], e["last"]), e["stamp"], e["where"], key, e["info"]]
                                for e in g][-200:]})
    return out


def _now_stamp():
    """Date and time from this computer's clock, with its time zone (e.g. IST, UTC+05:30)."""
    now = time.localtime()
    zone = time.tzname[now.tm_isdst > 0] if time.tzname else ""
    if " " in zone:
        zone = "".join(w[0] for w in zone.split() if w[:1].isalpha()).upper()
    off = time.strftime("%z", now)
    off = f"UTC{off[:3]}:{off[3:]}" if re.match(r"^[+-]\d{4}$", off or "") else ""
    return time.strftime("%Y-%m-%d %H:%M:%S", now), time.strftime("%d/%m/%Y", now), time.strftime("%H:%M:%S", now), \
        " ".join(x for x in (zone, f"({off})" if off else "") if x)


def _log_line(tdir, payload, key, first, last, info):
    """Adds one line for this batch to today's tracker file, Tracker_<type>\\Tracker_<date>\\tracker.txt."""
    stamp, date, clock, zone = _now_stamp()
    day = os.path.join(tdir, DAY_PREFIX + stamp[:10])
    os.makedirs(day, exist_ok=True)
    pad = str(info.get("pad") or 0) if info.get("pad") else "none"
    fields = [f"Project: {payload.get('project') or ''}", f"Type: {payload.get('extension') or ''}",
              f"Files: {payload.get('file_count') or ''}"]
    if info.get("label") == "File name":
        fields.append(f"File name: {info.get('text', '')}")
    else:
        fields += [f"In: {info.get('where', '')}", f"Text: {info.get('text', '')}"]
    fields += [f"Number: {info.get('position', '')}", f"Pad: {pad}", f"Between: {info.get('between', 'nothing')}",
               f"Numbers: {first} to {last}", f"Date: {date}", f"Time: {clock}{(' ' + zone) if zone else ''}", f"By: {who()}", f"Key: {key}"]
    with open(os.path.join(day, TRACKER_TXT), "a", encoding="utf-8", newline="\r\n") as f:
        f.write(" | ".join(x.replace("\r", " ").replace("\n", " ") for x in fields) + "\n")


def save_ranges(payload, summary):
    """After a batch: the numbers each range used are added to today's log
    (Tracker_<type>\\Tracker_<date>\\<what the values look like>.txt), and number_ranges.json keeps
    where each range got to (the file-name numbers also in filename_Numbercounter.txt)."""
    tdir = payload.get("tracker_dir")
    keys = payload.get("range_keys") or {}
    if not tdir or not keys:
        return
    try:
        with open(os.path.join(tdir, RANGES_FILE), encoding="utf-8") as f:
            data = json.load(f)
        data = data if isinstance(data, dict) else {}
    except (OSError, ValueError):
        data = {}
    stamp = time.strftime("%Y-%m-%d %H:%M:%S")
    infos = payload.get("range_info") or {}

    def note(key, rg, used, info):
        start, end = int(rg["start"]), int(rg["end"])
        step = be.pat.range_step(start, end)
        nxt = used[1] + step
        done = (step > 0 and nxt > end) or (step < 0 and nxt < end)
        data[key] = {"start": start, "end": end, "last_used": used, "next": None if done else nxt, "updated": stamp}
        try:
            _log_line(tdir, payload, key, used[0], used[1], info)
        except OSError:
            pass
        return None if done else nxt

    naming = payload.get("naming_prefix")
    if isinstance(naming, dict) and naming.get("range") and summary.get("fn_range") and "name" in keys:
        nxt = note(keys["name"], naming["range"], summary["fn_range"], infos.get("name") or {"label": "File name"})
        if nxt is not None:
            be.Tracker._write(os.path.join(tdir, "filename_Numbercounter.txt"), nxt)
    for r, used in (summary.get("rule_ranges") or {}).items():
        key = keys.get(str(r))
        u = payload["updates"][int(r)]
        rg = u.get("range") if u.get("txt") else (u.get("logic") or {}).get("range")
        if key and rg:
            note(key, rg, used, infos.get(str(r)) or {"label": "In"})
    try:
        with open(os.path.join(tdir, RANGES_FILE) + ".tmp", "w", encoding="utf-8") as f:
            json.dump(data, f, indent=2, ensure_ascii=False)
        os.replace(os.path.join(tdir, RANGES_FILE) + ".tmp", os.path.join(tdir, RANGES_FILE))
    except OSError:
        pass


# ----------------------------------------------------------------- history
HISTORY_LOCK = threading.Lock()
HISTORY_NAMES_MAX = 5000


def history_path():
    return os.path.join(os.path.dirname(LOG_PATH), "history.jsonl")


def _country():
    if os.name == "nt":
        try:
            import ctypes
            k = ctypes.windll.kernel32
            geo = k.GetUserGeoID(16)
            buf = ctypes.create_unicode_buffer(128)
            if k.GetGeoInfoW(geo, 8, buf, 128, 0):
                return buf.value
        except Exception:
            pass
    try:
        import locale
        loc = locale.getlocale()[0] or ""
    except Exception:
        loc = ""
    if "_" in loc:
        return loc.split("_", 1)[1].split(".")[0]
    return "" if loc in ("C", "POSIX") else loc


def _who():
    import getpass
    import platform
    try:
        user = getpass.getuser()
    except Exception:
        user = os.environ.get("USERNAME") or os.environ.get("USER") or ""
    lt = time.localtime()
    off = time.strftime("%z", lt)
    zone = time.tzname[lt.tm_isdst > 0] if time.tzname else ""
    return {
        "date": time.strftime("%d-%m-%Y", lt), "time": time.strftime("%H:%M:%S", lt),
        "timezone": zone, "utc_offset": f"{off[:3]}:{off[3:]}" if len(off) == 5 else off,
        "utc": time.strftime("%Y-%m-%dT%H:%M:%SZ", time.gmtime()),
        "country": _country(), "user_id": user, "domain": os.environ.get("USERDOMAIN", ""),
        "computer": os.environ.get("COMPUTERNAME") or socket.gethostname(),
        "windows": platform.platform(),
        "app": {"name": APP_NAME, "engine": getattr(be, "ENGINE_VERSION", None),
                "window": "own window" if "WindowApi" in globals() else "Edge"},
    }


def _file_sha256(path):
    import hashlib
    h = hashlib.sha256()
    try:
        with open(path, "rb") as f:
            for block in iter(lambda: f.read(1 << 20), b""):
                h.update(block)
    except OSError:
        return ""
    return h.hexdigest()


def _without_ranges(obj):
    if isinstance(obj, dict):
        return {k: _without_ranges(v) for k, v in obj.items() if k not in ("range", "rKey", "touched")}
    if isinstance(obj, list):
        return [_without_ranges(v) for v in obj]
    return obj


def _signature(parts):
    import hashlib
    return hashlib.sha256(json.dumps(parts, sort_keys=True, ensure_ascii=False, default=str).encode("utf-8")).hexdigest()[:20]


def _numbered(u):
    where = u if u.get("txt") else (u.get("logic") or {})
    if u.get("txt"):
        if u.get("type") == "txn":
            return (True, False)
        if u.get("type") == "pattern":
            return be.pat.n_roles(str(u.get("value") or ""))
        return (False, False)
    if where.get("mode") == be.MODE_TXN:
        return (True, False)
    if where.get("mode") == be.MODE_PATTERN:
        return be.pat.n_roles(str(where.get("pattern") or ""))
    return (False, False)


def _own_range(u):
    rg = u.get("range") if u.get("txt") else (u.get("logic") or {}).get("range")
    return rg if isinstance(rg, dict) and str(rg.get("start", "")).strip() != "" else None


def _rows_of(u):
    try:
        if u.get("txt"):
            return int(u.get("line_to")) - int(u.get("line_from")) + 1
        return int(u.get("end")) - int(u.get("start")) + 1
    except (TypeError, ValueError):
        return 1


def _span(first, count):
    return [first, first - count + 1]


def _name_series(naming):
    return name_key(naming) if isinstance(naming, dict) else f"name:{be.naming_spec(naming)['name']}#"


def history_plan(kind, data, project, ext, naming, updates, renaming, n, names_in=None, folder=None,
                 template=None, trk=None, txn_total=0, p_total=0, out_names=None, txn_next=None, fn_next=None):
    """What this run will do, in the form the history keeps (numbers it will use, names it will make)."""
    raw = [u for u in (data.get("updates") or [])] if updates else []
    ranges = []
    try:
        given = txn_next
        fn_next, txn_next = trk.peek() if trk else (None, None)
        txn_next = given if given is not None else txn_next
        p_next = trk.peek_prefix()[1] if trk and p_total else None
    except Exception:
        fn_next = txn_next = p_next = None
    for i, u in enumerate(raw):
        n_on, p_on = _numbered(u)
        if not (n_on or p_on):
            continue
        key = value_key(u)
        logic = u.get("logic") or {}
        if not is_custom(project) and not u.get("txt") and logic.get("mode") == be.MODE_TXN:
            key = f"data:{be.txn_prefix_of(logic)}{NUM_MARK}|0"
        rg = _own_range(u)
        if rg:
            try:
                start, end = int(rg["start"]), int(rg["end"])
                step = be.pat.range_step(start, end)
                count = n * _rows_of(u)
                last = start + step * (count - 1)
                last = min(last, end) if step > 0 else max(last, end)
                ranges.append({"key": key, "label": "numbers", "first": start, "last": last})
            except (TypeError, ValueError, KeyError):
                pass
            continue
        if n_on and txn_next is not None and txn_total:
            ranges.append({"key": key, "label": "TxnID numbers", "first": txn_next, "last": txn_next - txn_total + 1})
        if p_on and p_next is not None and p_total:
            ranges.append({"key": key + "|p", "label": "prefix numbers", "first": p_next, "last": p_next - p_total + 1})
    if renaming and out_names is None:
        try:
            spec = be.naming_spec(naming)
            exts = [ext if ext != be.ANY_FILE else os.path.splitext(x)[1] for x in (names_in or [""] * n)]
            if len(exts) < n:
                exts = [ext] * n
            own = be.range_file_numbers(naming, n)
            if own is not None:
                out_names = be.planned_names(naming, n, exts, own)
                ranges.append({"key": _name_series(naming), "label": "file numbers", "first": own[0], "last": own[-1]})
            elif spec["mode"] == "same":
                out_names = be.planned_names(naming, n, exts)
            elif trk:
                fn_peek = fn_next if fn_next is not None else be.file_numbers_next(trk, naming)
                out_names = be.planned_names(naming, n, exts, [fn_peek - i for i in range(n)])
                ranges.append({"key": _name_series(naming), "label": "file numbers", "first": fn_peek, "last": fn_peek - n + 1})
        except Exception:
            out_names = None
    sig_parts = {"kind": kind, "project": project, "type": ext, "what": data.get("what"),
                 "naming": _without_ranges(naming) if renaming else None, "updates": _without_ranges(raw),
                 "replaces": data.get("replaces") or [], "name_replaces": data.get("name_replaces") or []}
    if kind == "create":
        sig_parts.update({"template": (template or {}).get("sha256"), "n_files": n})
    else:
        sig_parts["folder"] = os.path.normcase(os.path.abspath(folder or ""))
    return {"kind": kind, "project": project, "type": ext, "signature": _signature(sig_parts),
            "ranges": ranges, "names": [os.path.basename(x) for x in (out_names or [])],
            "names_in": list(names_in or []), "folder": folder, "template": template}


def read_history(limit=None):
    out = []
    try:
        with open(history_path(), encoding="utf-8") as f:
            for line in f:
                try:
                    e = json.loads(line)
                except ValueError:
                    continue
                if isinstance(e, dict):
                    out.append(e)
    except OSError:
        return []
    return out[-limit:] if limit else out


def _overlap(a, b):
    lo1, hi1 = sorted((a["first"], a["last"]))
    lo2, hi2 = sorted((b["first"], b["last"]))
    lo, hi = max(lo1, lo2), min(hi1, hi2)
    return (lo, hi) if lo <= hi else None


def _when(e):
    return f"{e.get('date', '')} {e.get('time', '')}".strip()


def _shown_key(key):
    p = key.endswith("|p")
    key = key[:-2] if p else key
    k = key.split(":", 1)[-1].rsplit("|", 1)[0] if key.startswith(("data:", "name:")) else key
    return k.replace(NUM_MARK, "#") + (" (prefix numbers)" if p else "")


def history_warnings(plan):
    """Earlier runs on this computer by this user that this run would repeat."""
    warns = []
    names = {x.lower(): x for x in plan["names"]}
    today = time.strftime("%d-%m-%Y")
    names_in = {x.lower() for x in plan.get("names_in") or []}
    for e in reversed(read_history()):
        if e.get("status") != "done" or e.get("project") != plan["project"] or e.get("file_type") != plan["type"]:
            continue
        when = _when(e)
        what = "created" if e.get("task") == "create" else "updated"
        where = e.get("output_dir") or e.get("folder") or ""
        if e.get("signature") == plan["signature"]:
            if plan["kind"] == "create" and e.get("date") == today:
                warns.append(f"Same template and same settings: you already created {e.get('files_done', 0):,} files "
                             f"this way today at {e.get('time', '')}" + (f" (in {where})" if where else "") + ".")
            elif names_in & {x.lower() for x in e.get("names_in") or []} or names_in & {x.lower() for x in e.get("names") or []}:
                warns.append(f"Same update: you already made this change to the files in {plan['folder']} on {when}.")
        for a in plan["ranges"]:
            if a.get("label") == "numbers":
                continue
            for b in e.get("numbers") or []:
                if a["key"] == b.get("key"):
                    ov = _overlap(a, b)
                    if ov:
                        shown = _shown_key(a["key"])
                        span = f"{ov[0]}" if ov[0] == ov[1] else f"{ov[0]}–{ov[1]}"
                        warns.append(f"{a['label'].capitalize()} {span} for {shown} were already used on {when} "
                                     f"({what} {e.get('files_done', 0):,} files" + (f" in {where}" if where else "") + ").")
        if names:
            made = set(names) & {x.lower() for x in e.get("names") or []}
            if made:
                ex = names[sorted(made)[0]]
                warns.append(f"{len(made):,} of the file names this run makes were already {what} on {when}, "
                             f"e.g. {ex}" + (f" (in {where})" if where else "") + ".")
        if len(warns) >= 8:
            break
    seen, out = set(), []
    for w in warns:
        if w not in seen:
            seen.add(w)
            out.append(w)
    return out[:8]


def history_add(payload, summary=None, error=None, files=None):
    """One line per run in history.jsonl (this Windows user's app-data folder)."""
    plan = payload.get("history") or {}
    try:
        entry = dict(payload.get("who") or _who())
        entry.update({
            "id": uuid.uuid4().hex,
            "task": plan.get("kind"), "project": payload.get("project"), "file_type": payload.get("extension"),
            "status": "failed" if error else "done", "error": error,
            "signature": plan.get("signature"),
            "template": plan.get("template"), "folder": plan.get("folder") if plan.get("kind") == "update" else None,
            "files_in_folder": len(plan.get("names_in") or []) if plan.get("kind") == "update" else None,
            "names_in": (plan.get("names_in") or [])[:HISTORY_NAMES_MAX],
            "output_dir": (summary or {}).get("output_dir") or payload.get("output_dir"),
            "save_mode": payload.get("save_mode"), "inputs": payload.get("inputs"),
            "warnings_shown": payload.get("warnings") or [], "continued_after_warning": bool(payload.get("warnings")),
        })
        if summary:
            names = [os.path.basename(str(x)) for x in (files or [])]
            numbers = []
            for r in plan.get("ranges") or []:
                if r["label"] == "TxnID numbers" and summary.get("txn_range"):
                    numbers.append({**r, "first": summary["txn_range"][0], "last": summary["txn_range"][1]})
                elif r["label"] == "prefix numbers" and summary.get("prefix_range"):
                    numbers.append({**r, "first": summary["prefix_range"][0], "last": summary["prefix_range"][1]})
                elif r["label"] == "file numbers" and summary.get("fn_range"):
                    numbers.append({**r, "first": summary["fn_range"][0], "last": summary["fn_range"][1]})
            raw = (payload.get("inputs") or {}).get("updates") or []
            for i, used in (summary.get("rule_ranges") or {}).items():
                try:
                    numbers.append({"key": value_key(raw[int(i)]), "label": "numbers", "first": used[0], "last": used[1]})
                except (IndexError, ValueError, TypeError, KeyError):
                    pass
            entry.update({
                "files_done": len(names), "first_file": names[0] if names else None, "last_file": names[-1] if names else None,
                "names": names[:HISTORY_NAMES_MAX], "names_cut": len(names) > HISTORY_NAMES_MAX,
                "numbers": numbers, "seconds": round(summary.get("total") or 0, 2),
            })
        line = json.dumps(entry, ensure_ascii=False, default=str)
        with HISTORY_LOCK:
            with open(history_path(), "a", encoding="utf-8") as f:
                f.write(line + "\n")
    except Exception:
        LOG.error("history not written: %s", traceback.format_exc())


def history_rows(limit=200):
    rows = []
    for e in reversed(read_history()):
        rows.append({k: e.get(k) for k in ("date", "time", "timezone", "utc_offset", "country", "user_id", "computer",
                                          "task", "project", "file_type", "status", "error", "files_done", "first_file",
                                          "last_file", "output_dir", "folder", "continued_after_warning")})
        rows[-1]["numbers"] = [f"{_shown_key(str(x.get('key', '')))}: {x.get('first')}"
                               + ("" if x.get("first") == x.get("last") else f"–{x.get('last')}")
                               for x in e.get("numbers") or [] if isinstance(x, dict)]
        if len(rows) >= limit:
            break
    return rows


# ----------------------------------------------------------------- numbers log
def numbers_path():
    return os.path.join(os.path.dirname(LOG_PATH), "numbers_log.jsonl")


def _read_jsonl(path):
    out = []
    try:
        with open(path, encoding="utf-8") as f:
            for line in f:
                try:
                    e = json.loads(line)
                except ValueError:
                    continue
                if isinstance(e, dict):
                    out.append(e)
    except OSError:
        return []
    return out


def _append_jsonl(path, entries):
    if not entries:
        return
    with HISTORY_LOCK:
        with open(path, "a", encoding="utf-8") as f:
            for e in entries:
                f.write(json.dumps(e, ensure_ascii=False, default=str) + "\n")


def numbers_used(project, key):
    """[[first, last], ...] already used for this series in this project (every file type, every user
    whose logs were imported)."""
    spans = []
    for e in _read_jsonl(numbers_path()):
        if e.get("project") == project and e.get("series") == key:
            spans += [s for s in e.get("spans") or [] if isinstance(s, list) and len(s) == 2]
    return spans


def _merge(spans):
    out = []
    for a, b in sorted((min(a, b), max(a, b)) for a, b in spans):
        if out and a <= out[-1][1] + 1:
            out[-1][1] = max(out[-1][1], b)
        else:
            out.append([a, b])
    return out


def _span_text(spans, limit=6):
    if not spans:
        return "none"
    shown = [f"{a}" if a == b else f"{a}–{b}" for a, b in spans[:limit]]
    more = len(spans) - limit
    return ", ".join(shown) + (f" and {more} more" if more > 0 else "")


def _id_text(key, num):
    """A number as it appears in the files: "data:TX#|3" and 7 -> "TX007"."""
    body = key.split(":", 1)[-1]
    shape, _, pad = body.rpartition("|")
    try:
        pad = int(pad or 0)
    except ValueError:
        shape, pad = body, 0
    return shape.replace(NUM_MARK, str(num).zfill(pad))


def _ids_text(key, spans, limit=4):
    """[[7, 9], [13, 15]] -> "TX7 to TX9, and TX13 to TX15"."""
    parts = [_id_text(key, a) if a == b else f"{_id_text(key, a)} to {_id_text(key, b)}" for a, b in spans[:limit]]
    more = len(spans) - limit
    if more > 0:
        parts.append(f"{more} more group{'s' if more > 1 else ''}")
    return parts[0] if len(parts) == 1 else ", ".join(parts[:-1]) + " and " + parts[-1]


def numbers_review(project, raw, updates, n, mode):
    """Own projects: numbers of rules with their own Start/End that were already used in this project.
    Returns (duplicates to show, errors). With mode "skip" the used numbers are left out of the rules."""
    if not is_custom(project):
        return [], []
    dups, errors = [], []
    for i, u in enumerate(raw or []):
        where = u if u.get("txt") else (u.get("logic") or {})
        if str(where.get("source") or "new") != "new" or not any(_numbered(u)):
            continue
        rg = _own_range(u)
        if not rg:
            continue
        try:
            start, end = int(rg["start"]), int(rg["end"])
        except (TypeError, ValueError, KeyError):
            continue
        key = value_key(u)
        used = numbers_used(project, key)
        if not used:
            continue
        lo, hi = min(start, end), max(start, end)
        used_here = _merge([[max(a, lo), min(b, hi)] for a, b in _merge(used) if a <= hi and b >= lo])
        if not used_here:
            continue
        step = be.pat.range_step(start, end)
        need = n * _rows_of(u)
        last = start + step * (need - 1)
        last = min(last, end) if step > 0 else max(last, end)
        p_lo, p_hi = min(start, last), max(start, last)
        dup = [[max(a, p_lo), min(b, p_hi)] for a, b in used_here if a <= p_hi and b >= p_lo]
        if not dup:
            continue
        fr = be.pat.FreeRange(start, end, used_here)
        label = (f"Lines {u.get('line_from')}–{u.get('line_to')}" if u.get("txt")
                 else f"Column {str(u.get('col') or '').upper()}, rows {u.get('start')}–{u.get('end')}")
        if step < 0:
            dup = [[b, a] for a, b in reversed(dup)]
            used_here = [[b, a] for a, b in reversed(used_here)]
        dup_count = sum(abs(b - a) + 1 for a, b in dup)
        item = {"rule": i, "label": label, "series": _shown_key(key), "need": need,
                "range": [start, end], "dup_count": dup_count,
                "dup": _span_text(dup), "used": _span_text(used_here),
                "free": _span_text([list(x) for x in fr.free]), "free_count": fr.free_count,
                "enough": fr.free_count >= need,
                "batch_ids": _ids_text(key, [[start, last]]),
                "dup_ids": _ids_text(key, dup),
                "range_from": _id_text(key, start), "range_to": _id_text(key, end),
                "free_ids": _ids_text(key, [list(x) for x in fr.free]) if fr.free else "",
                "skip_ids": _ids_text(key, fr.spans(0, need)) if fr.free_count >= need else ""}
        dups.append(item)
        if mode == "skip":
            if fr.free_count < need:
                errors.append(f"{label} ({item['series']}) needs about {need:,} numbers but only {fr.free_count:,} "
                              f"numbers from {start} to {end} are not used yet. Raise the End number (or change the "
                              f"Start number) and try again.")
            else:
                target = updates[i] if updates[i].get("txt") else updates[i]["logic"]
                target["range"] = {**(target.get("range") or {}), "skip": [[min(a, b), max(a, b)] for a, b in used_here]}
    return dups, errors


def numbers_add(payload, summary):
    """After a run: the numbers each own-range rule used, one line per rule in numbers_log.jsonl."""
    try:
        raw = (payload.get("inputs") or {}).get("updates") or []
        who = payload.get("who") or _who()
        entries = []
        for r, used in (summary.get("rule_ranges") or {}).items():
            i = int(r)
            u = payload["updates"][i]
            if i >= len(raw) or be.rule_link(u) is not None:
                continue
            skip = be.rule_skip(u)
            spans = [list(x) for x in be.pat.FreeRange(used[0], used[1], skip).free] if skip else [[used[0], used[1]]]
            entries.append({
                "id": uuid.uuid4().hex, "project": payload.get("project"), "series": value_key(raw[i]),
                "shown": _shown_key(value_key(raw[i])), "spans": spans, "file_type": payload.get("extension"),
                "task": (payload.get("history") or {}).get("kind"), "files": summary.get("files_done") or payload.get("file_count"),
                "output_dir": summary.get("output_dir") or payload.get("output_dir"),
                "skipped_used": bool(skip), "duplicates_allowed": payload.get("numbers_mode") == "reuse",
                **{k: who.get(k) for k in ("date", "time", "timezone", "utc_offset", "country", "user_id", "computer")},
            })
        _append_jsonl(numbers_path(), entries)
    except Exception:
        LOG.error("numbers log not written: %s", traceback.format_exc())


def export_logs():
    counters = {}
    for project in all_projects():
        if not is_custom(project) and os.path.isdir(os.path.join(project_dir(project), "Tracker")):
            counters[project] = {"txn": load_txn_texts(project), "names": load_name_texts(project)}
    return {"bulk_file_generator_logs": 1, "exported": _who(),
            "history": read_history(), "numbers": _read_jsonl(numbers_path()), "counters": counters}


def _entry_id(e):
    if e.get("id"):
        return str(e["id"])
    import hashlib
    return hashlib.sha1(json.dumps(e, sort_keys=True, ensure_ascii=False, default=str).encode("utf-8")).hexdigest()


def import_logs(data):
    """Adds the entries of an exported logs file that aren't here yet; they keep their own user and
    computer names. New runs go on being logged under this user."""
    if not isinstance(data, dict) or not data.get("bulk_file_generator_logs"):
        raise ValueError("That isn't a logs file from this app (use Export logs to make one).")
    added = {}
    for name, path, current in (("history", history_path(), read_history()),
                                ("numbers", numbers_path(), _read_jsonl(numbers_path()))):
        have = {_entry_id(e) for e in current}
        new = []
        for e in data.get(name) or []:
            if isinstance(e, dict) and _entry_id(e) not in have:
                have.add(_entry_id(e))
                new.append(e)
        _append_jsonl(path, new)
        added[name] = len(new)
    merged = 0
    for project, c in (data.get("counters") or {}).items():
        if project not in all_projects() or is_custom(project) or not isinstance(c, dict):
            continue
        tx, nm = load_txn_texts(project), load_name_texts(project)
        for k, v in _lowest_keys((c.get("txn") or {}).items()).items():
            if v < tx.get(k, v + 1):
                tx[k] = v
                merged += 1
        for typ, m in (c.get("names") or {}).items():
            mine = nm.setdefault(str(typ), {})
            for k, v in _lowest_keys((m or {}).items()).items():
                if v < mine.get(k, v + 1):
                    mine[k] = v
                    merged += 1
        save_txn_texts(project, tx)
        save_name_texts(project, nm)
        write_safe_counters(project)
    added["counters"] = merged
    who = data.get("exported") or {}
    return {"added": added, "from": f"{who.get('user_id', '')} on {who.get('computer', '')}".strip(" on")}


def ranges_for(payload_updates, naming, extension, renaming=True):
    keys = {}
    if isinstance(naming, dict) and naming.get("range") and renaming and naming.get("mode") != "same":
        keys["name"] = name_key(naming)
    for i, u in enumerate(payload_updates or []):
        where = u if u.get("txt") else (u.get("logic") or {})
        src = str(where.get("source") or "new")
        if (where.get("range") and src == "new") or src.startswith("rule:"):
            keys[str(i)] = value_key(u)
    return keys


def range_errors(updates, naming, renaming=True):
    """Start/End numbers of the file name and of every rule that uses a number."""
    errors = []
    spec = naming if isinstance(naming, dict) else None
    if spec and renaming and spec.get("mode") != "same":
        err = be.range_error(spec.get("range"), "File name numbers")
        if err:
            errors.append(err)
    for i, u in enumerate(updates or []):
        logic = u.get("logic") or {}
        numbered = (u.get("type") == "txn" or (u.get("type") == "pattern" and any(be.pat.n_roles(str(u.get("value") or ""))))
                    if u.get("txt") else
                    logic.get("mode") == be.MODE_TXN or (logic.get("mode") == be.MODE_PATTERN
                                                         and any(be.pat.n_roles(str(logic.get("pattern") or "")))))
        if not numbered:
            continue
        src = str((u if u.get("txt") else logic).get("source") or "new")
        if src == "file" or src.startswith("rule:"):
            continue
        rg = u.get("range") if u.get("txt") else logic.get("range")
        err = be.range_error(rg, f"Rule {i + 1} numbers")
        if err:
            errors.append(err)
    return errors


# ----------------------------------------------------------------- state
UPLOADS = {}   # token -> {"path", "name"}
SCANS = {}     # token -> {"folder", "names"}  (folders searched for the update task)
JOBS = {}      # job id -> dict
TRACKER_LOCK = threading.Lock()   # one batch at a time touches the counters


def open_folder(path):
    if sys.platform.startswith("win"):
        os.startfile(path)  # noqa: S606 (Windows only)
    elif sys.platform == "darwin":
        subprocess.Popen(["open", path])
    else:
        subprocess.Popen(["xdg-open", path])


LOCK_NAME = "batch_running.lock"
LOCK_STALE = 12 * 3600


def take_lock(project):
    """One batch at a time per project, also across app windows and computers sharing the folder.
    Returns the lock file's path, or raises ValueError with who is running one."""
    path = os.path.join(project_dir(project), "Tracker", LOCK_NAME)
    os.makedirs(os.path.dirname(path), exist_ok=True)
    me = socket.gethostname()
    for _ in range(2):
        try:
            fd = os.open(path, os.O_CREAT | os.O_EXCL | os.O_WRONLY)
            with os.fdopen(fd, "w", encoding="utf-8") as f:
                f.write(f"{me}\n{os.getpid()}\n{time.strftime('%Y-%m-%d %H:%M:%S')}\n")
            return path
        except FileExistsError:
            try:
                with open(path, encoding="utf-8") as f:
                    host, pid, when = (f.read().splitlines() + ["", "", ""])[:3]
                age = time.time() - os.path.getmtime(path)
            except OSError:
                continue
            stale = age > LOCK_STALE or (host == me and pid.isdigit() and not _alive(int(pid)))
            if not stale:
                raise ValueError(f"A batch for this project is already running (started {when} on {host or 'another computer'}). "
                                 "Wait for it to finish, then try again, so both batches don't use the same numbers.")
            try:
                os.remove(path)
            except OSError:
                pass
    raise ValueError("Couldn't start the batch: the project's lock file can't be written.")


def _alive(pid):
    if pid == os.getpid():
        return True
    try:
        if os.name == "nt":
            import ctypes
            h = ctypes.windll.kernel32.OpenProcess(0x1000, False, pid)
            if not h:
                return False
            code = ctypes.c_ulong()
            ctypes.windll.kernel32.GetExitCodeProcess(h, ctypes.byref(code))
            ctypes.windll.kernel32.CloseHandle(h)
            return code.value == 259
        os.kill(pid, 0)
        return True
    except OSError:
        return False


def free_lock(path):
    if path:
        try:
            os.remove(path)
        except OSError:
            pass


def _run_engine(payload, on_progress, on_stage):
    if payload.get("kind") == "update":
        return be.run_update(
            folder=payload["folder"],
            file_names=payload["names"],
            what=payload["what"],
            naming_prefix=payload["naming_prefix"],
            updates=payload["updates"],
            tracker_dir=payload["tracker_dir"],
            save_mode=payload["save_mode"],
            output_dir=payload["output_dir"],
            parallel=payload["parallel"],
            progress_cb=on_progress,
            stage_cb=on_stage,
            replaces=payload.get("replaces"),
            name_replaces=payload.get("name_replaces"),
        )
    else:
        return be.run_batch(
            template_path=payload["template_path"],
            n_files=payload["n_files"],
            naming_prefix=payload["naming_prefix"],
            updates=payload["updates"],
            output_dir=payload["output_dir"],
            tracker_dir=payload["tracker_dir"],
            parallel=payload["parallel"],
            progress_cb=on_progress,
            stage_cb=on_stage,
        )


def run_job(job_id, payload):
    job = JOBS[job_id]

    def on_progress(done, total):
        job["done"], job["total"] = done, total

    def on_stage(text):
        job["stage"] = text

    project, ext = payload.get("project"), payload.get("extension")
    texts, start = payload.get("txn_texts") or [], None
    fn_text, fn_start, fn_path = payload.get("fn_text"), None, None
    try:
        with TRACKER_LOCK:
            job["status"] = "running"
            if texts:
                start = txn_next_for(project, texts)
                be.Tracker._write(shared_txn_path(project), start)
            if fn_text:
                fn_path = _type_fn_file(project, ext)
                fn_start = fn_next_for(project, ext, fn_text)
                be.Tracker._write(fn_path, fn_start)
            try:
                summary = _run_engine(payload, on_progress, on_stage)
            finally:
                try:
                    if texts:
                        now = be.Tracker._read(shared_txn_path(project))
                        if now < start:
                            data = load_txn_texts(project)
                            for t in texts:
                                data[tkey(t)] = min(now, data.get(tkey(t), be.DEFAULT_COUNTER_SEED))
                            save_txn_texts(project, data)
                    if fn_text:
                        now = be.Tracker._read(fn_path)
                        if now < fn_start:
                            data = load_name_texts(project)
                            m = data.setdefault(type_key(ext), {})
                            k = tkey(name_text(fn_text))
                            m[k] = min(now, m.get(k, now))
                            save_name_texts(project, data)
                    if texts or fn_text:
                        write_safe_counters(project)
                except (be.TrackerError, OSError):
                    LOG.error("counters by text not saved: %s", traceback.format_exc())
        job["files"] = summary.pop("files")
        save_ranges(payload, summary)
        job["summary"] = summary
        job["status"] = "done"
        out_dir = str(summary.get("output_dir") or payload.get("output_dir") or "")
        LOG.info("batch done: project %s, %s, %d files, template %.1f MB, %d changes, cores %s, "
                 "prepare %.1f s, write %.1f s, total %.1f s, output %s%s",
                 payload.get("project"), payload.get("extension"), len(job["files"]),
                 (summary.get("template_size") or 0) / 1e6, len(payload.get("updates") or []), summary.get("cores"),
                 summary.get("step1") or 0, summary.get("step3") or 0, summary.get("total") or 0, out_dir,
                 " (network folder)" if out_dir.startswith("\\\\") else "")
        job["stage"] = "Done"
        history_add(payload, summary, files=job["files"])
        numbers_add(payload, {**summary, "files_done": len(job["files"])})
    except Exception as e:  # report everything back to the page
        job["status"] = "error"
        if isinstance(e, (be.TrackerError, be.TemplateError)):
            job["error"] = str(e)          # plain-language message, shown as-is
        else:
            job["error"] = f"{type(e).__name__}: {e}"
        job["trace"] = traceback.format_exc()
        LOG.error("batch %s failed: %s", job_id, job["trace"])
        history_add(payload, error=job["error"])
    finally:
        free_lock(payload.get("lock"))
        mirror_later()


# ----------------------------------------------------------------- HTTP
MISMATCH_TEXT = ("This screen and the app are from different versions. Close the app and start it again; "
                 "if it keeps happening, build the .exe again from one complete copy of the project.")


def page_html():
    if _bundled is not None:
        return _bundled.UI_HTML
    with open(resource_path("ui.html"), encoding="utf-8") as f:
        return f.read()


def job_zip(job):
    """The finished batch as one .zip (made once, then reused)."""
    zip_path = os.path.join(UPLOAD_DIR, f"{job['id']}.zip")
    if not os.path.exists(zip_path):
        with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED) as zf:
            for fp in job["files"]:
                zf.write(fp, arcname=os.path.relpath(fp, job["summary"]["output_dir"]))
    return zip_path


class _Headers(dict):
    """Request headers sent by the page (looked up in any case)."""
    def get(self, key, default=None):
        return super().get(str(key).lower(), default)


class Request:
    """One request from the page, answered in memory. The page calls the app through its
    window (WindowApi.request); nothing listens on a network port."""

    def __init__(self, method, path, headers, body):
        self.command, self.path = method, path
        self.headers = _Headers({str(k).lower(): str(v) for k, v in (headers or {}).items()})
        self.rfile = body
        self.status, self.body = 200, b"{}"

    def _json(self, obj, status=200):
        self.status, self.body = status, json.dumps(obj).encode("utf-8")

    def _read_json(self):
        length = int(self.headers.get("Content-Length") or 0)
        return json.loads(self.rfile.read(length) or b"{}")

    def _safely(self, route):
        """Runs a request; any unexpected error is logged and reported to the page as a
        message, instead of the connection just dropping ("Failed to fetch")."""
        try:
            route()
            if self.command == "POST":
                mirror_later()                    # copy any change to the shared folder too
        except Exception as e:
            LOG.error("request %s %s failed: %s", self.command, self.path, traceback.format_exc())
            try:
                self._json({"error": f"Something went wrong in the app ({type(e).__name__}: {e}). "
                                     f"Details are in {LOG_PATH}"}, 500)
            except Exception:
                pass

    # routes
    def _get(self):
        url = urlparse(self.path)
        q = parse_qs(url.query)
        p = url.path

        if p == "/api/history":
            return self._json({"rows": history_rows(), "path": history_path(), "numbers_path": numbers_path(), "who": _who()})

        if p == "/api/logs/export":
            return self._json(export_logs())

        if p == "/api/config":
            cfg = load_config()
            return self._json({
                "projects": all_projects(),
                "custom_projects": custom_projects(), "removed_projects": removed_projects(),
                "custom_extensions": list(OWN_PROJECT_EXTRA),
                "free_projects": free_builtin(),
                "projects_root": PROJECTS_ROOT,
                "shared_folder": shared_status(),
                "tasks": cfg["tasks"],
                "limits": {
                    "prefix_max": be.MAX_PREFIX_LENGTH,
                    "txn_min": be.TXN_PREFIX_MIN,
                    "txn_max": be.TXN_PREFIX_MAX,
                    "lowest": be.LOWEST_ALLOWED_NUMBER,
                },
                "config_path": None if _bundled is not None else CONFIG_PATH,
            })

        if p == "/api/tracker":
            project = (q.get("project") or [""])[0]
            ext = (q.get("ext") or [""])[0]
            if not project:
                return self._json({"error": "project required"}, 400)
            if project not in all_projects():
                return self._json({"error": "Select a valid project."}, 400)
            if not ext:                        # no file type chosen yet: no tracker folder is made
                return self._json({"fn_next": None, "txn_next": None, "pfn_next": None, "ptxn_next": None,
                                   "tracker_dir": None, "type": None, "starts": start_values(project, ".xlsx"),
                                   "used_elsewhere": {}, "project_dir": project_dir(project),
                                   "recycle_ok": recycle_bin_ok(project_dir(project)) if is_custom(project) else False,
                                   "default_output": default_output_for(project), "custom": is_custom(project)})
            try:
                trk = tracker_for(project, ext)
                fn_next, txn_next = trk.peek()
                pfn_next, ptxn_next = trk.peek_prefix() if is_custom(project) else (None, None)
            except (be.TrackerError, OSError) as e:
                return self._json({"error": str(e)}, 500)
            used = load_used(project)
            return self._json({
                "fn_next": fn_next, "txn_next": txn_next, "pfn_next": pfn_next, "ptxn_next": ptxn_next,
                "tracker_dir": trk.tracker_dir, "txn_file": trk.txnid_file if is_custom(project) else _texts_path(project),
                "txn_by_text": None if is_custom(project) else load_txn_texts(project), "txn_seed": be.DEFAULT_COUNTER_SEED,
                "fn_by_text": None if is_custom(project) else load_name_texts(project).get(type_key(ext), {}),
                "fn_seed": start_values(project, ext)["fn"],
                "type": type_key(ext), "starts": start_values(project, ext),
                "used_elsewhere": {k: v for k, v in used.items() if k != type_key(ext)},
                "ranges": load_ranges_all(trk.tracker_dir) if is_custom(project) else [],
                "project_dir": project_dir(project),
                "recycle_ok": recycle_bin_ok(project_dir(project)) if is_custom(project) else False,
                "default_output": default_output_for(project),
                "custom": is_custom(project),
            })

        if p == "/api/setups":
            project = (q.get("project") or [""])[0]
            if not is_custom(project):
                return self._json({"setups": {}})
            return self._json({"setups": load_setups(project)})

        if p == "/api/txt-match":
            token = (q.get("token") or [""])[0]
            src = UPLOADS.get(token) or SCANS.get(token)
            if not src:
                return self._json({"error": "Upload or find the files again."}, 404)
            path = src["path"] if "path" in src else os.path.join(src["folder"], src["names"][0])
            try:
                rule = {"free": True, "like": {"before": (q.get("before") or [""])[0], "after": (q.get("after") or [""])[0]}}
                lf, lt = int((q.get("from") or ["1"])[0]), int((q.get("to") or ["1"])[0])
                lines = be.txt.split_lines(be.txt.read_text(path))
                like = be.txt.like_of(rule)
                hits = [li + 1 for li in range(max(0, lf - 1), min(lt, len(lines)))
                        if be.txt.span(lines[li][0], rule, 1, 1, like) is not None]
            except (ValueError, OSError, be.txt.TxtError) as e:
                return self._json({"error": str(e)}, 400)
            return self._json({"count": len(hits), "lines": hits[:8]})

        if p == "/api/txt-lines":
            token = (q.get("token") or [""])[0]
            src = UPLOADS.get(token) or SCANS.get(token)
            if not src:
                return self._json({"error": "Upload or find the files again."}, 404)
            path = src["path"] if "path" in src else os.path.join(src["folder"], src["names"][0])
            try:
                start = int((q.get("from") or ["1"])[0])
                count = min(500, int((q.get("count") or ["200"])[0]))
                mod = be.text_module(path)
                info = mod.view(mod.read_text(path), start, count)
            except (ValueError, OSError, be.txt.TxtError, be.csvf.CsvError) as e:
                return self._json({"error": str(e)}, 400)
            info.pop("lengths", None)
            info.pop("field_counts", None)
            return self._json(info)

        if p.startswith("/api/job/"):
            job = JOBS.get(p.rsplit("/", 1)[-1])
            if not job:
                return self._json({"error": "unknown job"}, 404)
            public = {k: v for k, v in job.items() if k not in ("files", "trace")}
            public["file_count"] = len(job.get("files") or [])
            return self._json(public)

        self._json({"error": MISMATCH_TEXT}, 404)

    def _post(self):
        p = urlparse(self.path).path

        if p == "/api/upload":
            mismatch = engine_mismatch()
            if mismatch:
                return self._json({"error": mismatch}, 500)
            length = int(self.headers.get("Content-Length") or 0)
            name = os.path.basename(self.headers.get("X-Filename", "template.xlsx"))
            if length <= 0:
                return self._json({"error": "Empty file."}, 400)
            if length > MAX_UPLOAD_BYTES:
                return self._json({"error": "File is larger than 100 MB."}, 400)
            token = uuid.uuid4().hex
            folder = os.path.join(UPLOAD_DIR, token)
            os.makedirs(folder)
            path = os.path.join(folder, name)
            with open(path, "wb") as f:
                remaining = length
                while remaining:
                    chunk = self.rfile.read(min(1 << 20, remaining))
                    if not chunk:
                        break
                    f.write(chunk)
                    remaining -= len(chunk)
            want = str(self.headers.get("X-Extension") or "").lower()
            have = os.path.splitext(name)[1].lower()
            if want == be.ANY_FILE:
                why = be.other_file_error(name) or ("Images, video and audio files can't be used as templates."
                                                    if be.is_media_file(path) else None)
                if why:
                    return self._json({"error": why}, 400)
            elif want and have != want:
                return self._json({"error": f"This is a {have or 'file without an extension'} file, but "
                                            f"{want} is selected in step 3. Choose a {want} file, or change "
                                            f"the file extension in step 3."}, 400)
            if be.is_text_path(name):
                mod = be.text_module(name)
                try:
                    info = mod.view(mod.read_text(path))
                except (be.txt.TxtError, be.csvf.CsvError) as e:
                    return self._json({"error": str(e)}, 400)
                UPLOADS[token] = {"path": path, "name": name}
                extra = {} if be.is_csv_path(name) else {"rows": []}
                return self._json({"token": token, "name": name, "kind": "csv" if be.is_csv_path(name) else "txt", **info,
                                   **extra, "sheet": None, "max_row": info["line_count"], "max_col": 0})
            try:
                rows, dims, sheet_name = be.preview_template(path)
                be.check_template(path)          # make sure the exact-copy engine can use it
            except be.TemplateError as e:
                return self._json({"error": str(e)}, 400)
            except Exception as e:
                return self._json({"error": f"Could not read this file as Excel: {e}"}, 400)
            UPLOADS[token] = {"path": path, "name": name}
            return self._json({"token": token, "name": name, "rows": rows, "sheet": sheet_name,
                               "max_row": dims[0], "max_col": dims[1]})

        if p == "/api/netpay-texts":
            data = self._read_json() or {}
            project, ext = str(data.get("project") or ""), str(data.get("extension") or ".xlsx")
            if project not in all_projects() or is_custom(project):
                return self._json({"notes": []})
            try:
                ensure_tracker(project, ext)
                notes = ensure_texts(project, ext, [str(t) for t in data.get("txn_texts") or [] if str(t).strip()],
                                     str(data.get("name") or "").strip() or None, data.get("folders") or [])
            except (OSError, be.TrackerError, ValueError) as e:
                return self._json({"error": str(e)}, 400)
            return self._json({"notes": notes, "txn_by_text": load_txn_texts(project),
                               "fn_by_text": load_name_texts(project).get(type_key(ext), {})})

        if p == "/api/logs/import":
            try:
                return self._json(import_logs((self._read_json() or {}).get("data")))
            except ValueError as e:
                return self._json({"error": str(e)}, 400)

        if p == "/api/tracker/reset":
            data = self._read_json()
            project = str(data.get("project") or "")
            if project not in all_projects():
                return self._json({"error": "Select a valid project."}, 400)
            if any(j.get("status") in ("queued", "running") for j in JOBS.values()):
                return self._json({"error": "Wait until the files being made now are finished."}, 400)
            try:
                n = reset_counters(project, str(data.get("extension") or ".xlsx"), bool(data.get("all")),
                                   data.get("values") or {})
            except (ValueError, OSError, be.TrackerError) as e:
                return self._json({"error": str(e)}, 400)
            return self._json({"ok": True, "folders": n})

        if p in ("/api/setups/save", "/api/setups/delete"):
            data = self._read_json()
            project, name = str(data.get("project") or ""), str(data.get("name") or "").strip()
            if not is_custom(project):
                return self._json({"error": "Saved setups are for your own projects."}, 400)
            if not name:
                return self._json({"error": "Give the setup a name."}, 400)
            setups = load_setups(project)
            if p.endswith("save"):
                setups[name] = {**(data.get("setup") or {}), "saved": time.strftime("%Y-%m-%d %H:%M")}
            else:
                setups.pop(name, None)
            try:
                save_setups(project, setups)
            except OSError as e:
                return self._json({"error": f"Couldn't save: {e}"}, 500)
            return self._json({"setups": setups})

        if p == "/api/projects/delete":
            data = self._read_json()
            try:
                folder = delete_project(str(data.get("name") or ""), bool(data.get("delete_folder")))
            except (ValueError, OSError) as e:
                return self._json({"error": f"Couldn't delete the project: {e}" if isinstance(e, OSError) else str(e)}, 400)
            return self._json({"folder": folder, "deleted_folder": bool(data.get("delete_folder")),
                               "projects": all_projects(), "custom_projects": custom_projects(),
                               "removed_projects": removed_projects()})

        if p == "/api/projects/restore":
            data = self._read_json()
            try:
                folder = restore_project(str(data.get("name") or ""))
            except (ValueError, OSError) as e:
                return self._json({"error": str(e)}, 400)
            return self._json({"name": os.path.basename(folder), "projects": all_projects(),
                               "custom_projects": custom_projects(), "removed_projects": removed_projects()})

        if p == "/api/projects/create":
            data = self._read_json()
            name = str(data.get("name") or "")
            try:
                file_start = int(data.get("file_start") or DEFAULT_PROJECT_START)
                txn_start = int(data.get("txn_start") or DEFAULT_PROJECT_START)
                p_file_start = int(data.get("prefix_file_start") or DEFAULT_PROJECT_START)
                p_txn_start = int(data.get("prefix_txn_start") or DEFAULT_PROJECT_START)
            except (TypeError, ValueError):
                return self._json({"error": "Starting numbers must be whole numbers."}, 400)
            try:
                folder = create_project(name, file_start, txn_start, p_file_start, p_txn_start)
            except (ValueError, OSError) as e:
                return self._json({"error": str(e)}, 400)
            return self._json({"name": os.path.basename(folder), "folder": folder, "projects": all_projects(),
                               "custom_projects": custom_projects(), "removed_projects": removed_projects()})

        if p == "/api/generate":
            data = self._read_json()
            errors = []
            upload = UPLOADS.get(data.get("token"))
            if not upload:
                errors.append("Upload the template again (session expired).")
            project = data.get("project") or ""
            if project not in all_projects():
                errors.append("Select a valid project.")
            custom = is_custom(project)
            try:
                n_files = int(data.get("n_files"))
                if n_files < 1:
                    raise ValueError
            except (TypeError, ValueError):
                errors.append("Total files must be a positive whole number.")
                n_files = 0
            if custom:
                prefix = data.get("naming") or {}
                range_errs = range_errors(data.get("updates"), prefix)
                errors += range_errs
                err = None if range_errs else be.validate_naming(prefix)
            else:
                prefix = str(data.get("naming_prefix") or "").strip()
                err = be.validate_name(prefix)
            if err:
                errors.append(f"File name: {err}" if custom else f"Naming prefix: {err}")
            updates = free_updates(data.get("updates") or [], custom)
            is_txt = bool(upload) and be.is_text_path(upload["path"])
            errors += (be.validate_txt(updates, None, upload["path"]) if is_txt
                       else be.validate_updates(updates, free=custom))
            output_dir = str(data.get("output_dir") or "").strip()
            if not output_dir:
                errors.append("Output folder is required.")
            sel = selected_type(data, upload["path"] if upload else "")
            if project in all_projects() and sel not in allowed_types(project, data.get("task") or CREATE_TASK):
                errors.append(f"{'Other files' if sel == be.ANY_FILE else sel + ' files'} can't be made in {project}.")
            if not errors:
                # no negative numbers: check there is room left in the counters
                try:
                    trk = tracker_for(project, sel)
                    fn_next, txn_next = trk.peek()
                    if custom:
                        fn_next = be.file_numbers_next(trk, prefix)
                    else:
                        ensure_texts(project, sel, batch_texts(updates), prefix, [output_dir])
                        txn_next = txn_next_for(project, batch_texts(updates))
                        fn_next = fn_next_for(project, sel, prefix)
                    if is_txt:
                        errors += be.validate_txt(updates, txn_next, upload["path"])
                        per_file = be.txt_slots(upload["path"], updates) if not errors else 0
                        p_per = be.txt_slots(upload["path"], updates, True) if custom and not errors else 0
                    else:
                        per_file = be.txn_ids_per_file(updates)
                        p_per = be.txn_ids_per_file(updates, True) if custom else 0
                    errors += be.check_capacity(fn_next, txn_next, n_files, per_file)
                    if custom:
                        errors += be.prefix_capacity(trk, n_files * p_per)
                except be.TrackerError as e:
                    errors.append(str(e))
            if errors:
                return self._json({"errors": new_text_hint(errors, custom)}, 400)

            job_id = uuid.uuid4().hex[:12]
            JOBS[job_id] = {
                "id": job_id, "status": "queued", "stage": "Waiting...",
                "done": 0, "total": n_files,
                "zip_name": f"{slug(project)}_{slug(be.naming_spec(prefix)['name'])}_bulk_files.zip",
            }
            if data.get("preview"):
                if not custom:
                    return self._json({"error": "Preview is for your own projects."}, 400)
                try:
                    return self._json(run_preview("create", {
                        "project": project, "extension": sel, "template_path": upload["path"],
                        "naming_prefix": prefix, "updates": updates}))
                except (be.TemplateError, be.TrackerError, ValueError) as e:
                    return self._json({"errors": [str(e)]}, 400)
            mode = data.get("numbers_mode")
            dups, num_errs = numbers_review(project, data.get("updates") or [], updates, n_files, mode)
            if num_errs:
                JOBS.pop(job_id, None)
                return self._json({"errors": num_errs}, 400)
            if dups and mode not in ("skip", "reuse"):
                JOBS.pop(job_id, None)
                return self._json({"number_dups": dups})
            template = {"name": upload.get("name"), "sha256": _file_sha256(upload["path"]),
                        "size": os.path.getsize(upload["path"]) if os.path.exists(upload["path"]) else None}
            plan = history_plan("create", data, project, sel, prefix, updates, True, n_files, trk=trk,
                                txn_total=n_files * per_file, p_total=n_files * p_per, template=template,
                                txn_next=None if custom else txn_next_for(project, batch_texts(updates)),
                                fn_next=None if custom else fn_next_for(project, sel, prefix))
            warns = history_warnings(plan)
            if warns and not data.get("history_ok"):
                JOBS.pop(job_id, None)
                return self._json({"history_warnings": warns})
            payload = {
                "history": plan, "warnings": warns, "who": _who(), "numbers_mode": mode if dups else None,
                "inputs": {k: v for k, v in data.items() if k not in ("token", "preview", "history_ok")},
                "txn_texts": [] if custom else batch_texts(updates), "fn_text": None if custom else prefix,
                "template_path": upload["path"], "n_files": n_files, "project": project,
                "naming_prefix": prefix, "updates": updates,
                "output_dir": os.path.abspath(os.path.expanduser(output_dir)),
                "tracker_dir": ensure_tracker(project, sel),
                "range_keys": ranges_for(data.get("updates"), prefix, sel) if custom else {}, "extension": sel,
                "range_info": range_info(data.get("updates"), prefix, sel) if custom else {}, "file_count": n_files,
                "parallel": bool(data.get("parallel", True)),
            }
            if custom:
                try:
                    payload["lock"] = take_lock(project)
                except (ValueError, OSError) as e:
                    JOBS.pop(job_id, None)
                    return self._json({"errors": [str(e)]}, 409)
            remember_used(project, sel, prefix, updates)
            threading.Thread(target=run_job, args=(job_id, payload), daemon=True).start()
            return self._json({"job": job_id})

        if p == "/api/scan-folder":
            mismatch = engine_mismatch()
            if mismatch:
                return self._json({"error": mismatch}, 500)
            data = self._read_json()
            ext = str(data.get("extension") or ".xlsx")
            try:
                scan = be.scan_folder(str(data.get("folder") or ""), ext)
            except be.TemplateError as e:
                return self._json({"error": str(e)}, 400)
            except OSError as e:
                return self._json({"error": f"Can't read that folder: {e}"}, 400)
            files = scan["files"]
            good = [f for f in files if not f.get("error")]
            bad = [f for f in files if f.get("error")]
            preview = None
            if good and be.is_text_path(ext):
                try:
                    first = os.path.join(scan["folder"], good[0]["name"])
                    mod = be.text_module(first)
                    info = mod.view(mod.read_text(first))
                    preview = {"name": good[0]["name"], "kind": "csv" if be.is_csv_path(first) else "txt",
                               **info, **({} if be.is_csv_path(first) else {"rows": []})}
                except Exception:
                    preview = None
            elif good:
                try:
                    rows, dims, sheet = be.preview_template(os.path.join(scan["folder"], good[0]["name"]))
                    preview = {"name": good[0]["name"], "rows": rows, "sheet": sheet,
                               "max_row": dims[0], "max_col": dims[1]}
                except Exception:
                    preview = None
            token = uuid.uuid4().hex
            SCANS[token] = {"folder": scan["folder"], "names": [f["name"] for f in good]}
            row_counts = [f["rows"] for f in good if f.get("rows")]
            return self._json({
                "token": token, "folder": scan["folder"], "count": len(good),
                "total_size": sum(f["size"] for f in good),
                "first": [f["name"] for f in good[:3]], "last": good[-1]["name"] if good else None,
                "rows_min": min(row_counts) if row_counts else None,
                "rows_max": max(row_counts) if row_counts else None,
                "sheets": sorted({f.get("sheet") for f in good if f.get("sheet")}),
                "skipped": [f["name"] for f in bad][:5], "skipped_count": len(bad),
                "preview": preview,
            })

        if p == "/api/replace-count":
            data = self._read_json()
            scan = SCANS.get(data.get("token"))
            if not scan:
                return self._json({"error": "Search the folder again (the list of files has expired)."}, 400)
            rules, errs = rsup.clean_rules([data.get("rule") or {}])
            if errs:
                return self._json({"error": errs[0].split(": ", 1)[-1]}, 400)
            rule = rules[0]
            started, per_file = time.time(), []
            for nm in scan["names"]:
                if time.time() - started > 20 and per_file:
                    break
                try:
                    inside, anywhere = be.count_replace(os.path.join(scan["folder"], nm), rule)
                    per_file.append({"name": nm, "inside": inside, "anywhere": anywhere})
                except (be.TemplateError, OSError, ValueError) as e:
                    per_file.append({"name": nm, "error": str(e)})
            ok = [f for f in per_file if "error" not in f]
            return self._json({
                "files": len(scan["names"]), "checked": len(per_file),
                "first": per_file[0] if per_file else None,
                "inside": sum(f["inside"] for f in ok), "anywhere": sum(f["anywhere"] for f in ok),
                "with": sum(1 for f in ok if f["inside"]), "without": [f["name"] for f in ok if not f["inside"]][:5],
                "without_count": sum(1 for f in ok if not f["inside"]),
                "unreadable": [f["name"] for f in per_file if "error" in f][:3],
            })

        if p == "/api/replace-names":
            data = self._read_json()
            scan = SCANS.get(data.get("token"))
            if not scan:
                return self._json({"error": "Search the folder again (the list of files has expired)."}, 400)
            rules, errs = rsup.clean_rules(data.get("rules") or [])
            if errs or not rules:
                return self._json({"error": (errs[0].split(": ", 1)[-1]) if errs else "type the text to find."}, 400)
            old = list(scan["names"])
            new = rsup.new_names(old, rules)
            changed = [[a, b] for a, b in zip(old, new) if a != b]
            problems = rsup.name_problems(old, rules)
            batch = {x.lower() for x in old}
            try:
                existing = {x.lower() for x in os.listdir(scan["folder"])}
            except OSError:
                existing = set()
            taken = [b for a, b in changed if b.lower() in existing and b.lower() not in batch][:3]
            return self._json({"files": len(old), "changed": len(changed), "examples": changed[:5],
                               "problems": problems, "taken": taken})

        if p == "/api/update":
            data = self._read_json()
            errors = []
            scan = SCANS.get(data.get("token"))
            if not scan:
                errors.append("Search the folder again (the list of files has expired).")
            project = data.get("project") or ""
            if project not in all_projects():
                errors.append("Select a valid project.")
            custom = is_custom(project)
            if scan and not custom and any(not nm.lower().endswith(be.STANDARD_EXTENSIONS) for nm in scan["names"]):
                errors.append(f"{project} works with {', '.join(allowed_types(project, UPDATE_TASK))} files only.")
            what = data.get("what")
            if what not in (be.WHAT_NAMES, be.WHAT_DATA, be.WHAT_BOTH):
                errors.append("Choose what to update: file names, data, or both.")
            renaming = what in (be.WHAT_NAMES, be.WHAT_BOTH)
            changing_data = what in (be.WHAT_DATA, be.WHAT_BOTH)
            prefix = (data.get("naming") or {}) if custom else str(data.get("naming_prefix") or "").strip()
            range_errs = range_errors((data.get("updates") or []) if changing_data else [], prefix, renaming) if custom else []
            errors += range_errs
            if renaming and not range_errs:
                err = be.validate_naming(prefix) if custom else be.validate_name(prefix)
                if err:
                    errors.append(f"File name: {err}" if custom else f"Naming prefix: {err}")
            updates = free_updates((data.get("updates") or []) if changing_data else [], custom)
            replaces, rep_errs = rsup.clean_rules(data.get("replaces")) if changing_data else ([], [])
            errors += rep_errs
            name_replaces, nrep_errs = rsup.clean_rules(data.get("name_replaces"))
            errors += [e.replace("Find and replace", "Find and replace in file names") for e in nrep_errs]
            if name_replaces and renaming:
                errors.append("File names come from your naming settings here; find and replace in file names "
                              "works with 'Data only'.")
            elif name_replaces and scan:
                errors += rsup.name_problems(list(scan["names"]), name_replaces)
            is_txt = bool(scan) and bool(scan["names"]) and be.is_text_path(scan["names"][0])
            if changing_data and is_txt:
                if updates or not (replaces or name_replaces):
                    errors += be.validate_txt(updates, None, scan["names"][0])
            elif changing_data:
                if not updates and not replaces and not name_replaces:
                    errors.append("Add at least one column to update, or a find and replace.")
                if updates:
                    errors += be.validate_updates(updates, free=custom)
            save_mode = data.get("save_mode")
            if save_mode not in (be.SAVE_IN_PLACE, be.SAVE_COPIES):
                errors.append("Choose where to save the updated files.")
            output_dir = str(data.get("output_dir") or "").strip()
            if save_mode == be.SAVE_COPIES and not output_dir:
                errors.append("Choose the folder for the updated copies.")
            n = len(scan["names"]) if scan else 0
            if scan and not n:
                errors.append("That folder has no files to update.")
            trk, hist_txn, hist_p = None, 0, 0
            if (custom and renaming and be.naming_spec(prefix)["mode"] == "same" and save_mode == be.SAVE_IN_PLACE
                    and n > 1 and not be.validate_naming(prefix)
                    and any(os.sep in x for x in be.planned_names(prefix, n, [""] * n, [1] * n))):
                errors.append("Giving every file the same name needs 'Save copies in another folder' "
                              "(each file goes in its own subfolder).")
            sel = selected_type(data, scan["names"][0] if scan and scan["names"] else "")
            if project in all_projects() and sel not in allowed_types(project, UPDATE_TASK):
                errors.append(f"{'Other files' if sel == be.ANY_FILE else sel + ' files'} can't be updated in {project}.")
            if not errors:
                try:
                    trk = tracker_for(project, sel)
                    fn_next, txn_next = trk.peek()
                    if custom and renaming:
                        fn_next = be.file_numbers_next(trk, prefix)
                    if not custom:
                        ensure_texts(project, sel, batch_texts(updates), prefix if renaming else None,
                                     [output_dir, scan["folder"]])
                        txn_next = txn_next_for(project, batch_texts(updates))
                        if renaming:
                            fn_next = fn_next_for(project, sel, prefix)
                    if is_txt and changing_data and not updates:
                        pass                               # find and replace only: no numbers needed
                    elif is_txt and changing_data:
                        errors += be.validate_txt(updates, txn_next, scan["names"][0])
                        need = 0 if errors else sum(be.txt_slots(os.path.join(scan["folder"], nm), updates)
                                                    for nm in scan["names"])
                        if custom and not errors:
                            hist_p = sum(be.txt_slots(os.path.join(scan["folder"], nm), updates, True) for nm in scan["names"])
                            errors += be.prefix_capacity(trk, hist_p)
                        errors += be.check_capacity(fn_next if renaming else 10 ** 12, txn_next, 1, need)
                        hist_txn = need
                        if renaming:
                            errors += be.check_capacity(fn_next, txn_next, n, 0)
                    else:
                        per_file = be.txn_ids_per_file(updates) if changing_data else 0
                        errors += be.check_capacity(fn_next if renaming else 10 ** 12, txn_next, n, per_file)
                        hist_txn = n * per_file
                        if custom and changing_data:
                            hist_p = n * be.txn_ids_per_file(updates, True)
                            errors += be.prefix_capacity(trk, hist_p)
                except be.TrackerError as e:
                    errors.append(str(e))
            if errors:
                return self._json({"errors": new_text_hint(errors, custom)}, 400)

            if data.get("preview"):
                if not custom:
                    return self._json({"error": "Preview is for your own projects."}, 400)
                try:
                    return self._json(run_preview("update", {
                        "project": project, "extension": sel, "folder": scan["folder"], "names": list(scan["names"]), "what": what,
                        "naming_prefix": prefix, "updates": updates, "replaces": replaces, "name_replaces": name_replaces}))
                except (be.TemplateError, be.TrackerError, ValueError) as e:
                    return self._json({"errors": [str(e)]}, 400)
            mode = data.get("numbers_mode")
            dups, num_errs = numbers_review(project, (data.get("updates") or []) if changing_data else [], updates, n, mode)
            if num_errs:
                return self._json({"errors": num_errs}, 400)
            if dups and mode not in ("skip", "reuse"):
                return self._json({"number_dups": dups})
            renamed = None
            if name_replaces:
                renamed = [b for a, b in zip(scan["names"], rsup.new_names(list(scan["names"]), name_replaces)) if a != b]
            plan = history_plan("update", data, project, sel, prefix, updates, renaming, n, names_in=list(scan["names"]),
                                folder=scan["folder"], trk=trk, txn_total=hist_txn, p_total=hist_p,
                                out_names=renamed if not renaming else None,
                                txn_next=None if custom else txn_next_for(project, batch_texts(updates)),
                                fn_next=None if custom or not renaming else fn_next_for(project, sel, prefix))
            warns = history_warnings(plan)
            if warns and not data.get("history_ok"):
                return self._json({"history_warnings": warns})
            job_id = uuid.uuid4().hex[:12]
            JOBS[job_id] = {
                "id": job_id, "status": "queued", "stage": "Waiting...", "done": 0, "total": n,
                "zip_name": f"{slug(project)}_updated_files.zip",
            }
            payload = {
                "history": plan, "warnings": warns, "who": _who(), "numbers_mode": mode if dups else None,
                "inputs": {k: v for k, v in data.items() if k not in ("token", "preview", "history_ok")},
                "txn_texts": [] if custom else batch_texts(updates), "fn_text": prefix if renaming and not custom else None,
                "kind": "update", "folder": scan["folder"], "names": list(scan["names"]),
                "what": what, "naming_prefix": prefix, "updates": updates, "replaces": replaces, "name_replaces": name_replaces,
                "tracker_dir": ensure_tracker(project, sel), "save_mode": save_mode,
                "range_keys": ranges_for((data.get("updates") or []) if changing_data else [], prefix, sel, renaming) if custom else {}, "extension": sel,
                "range_info": range_info((data.get("updates") or []) if changing_data else [], prefix, sel, renaming) if custom else {},
                "file_count": len(scan["names"]), "project": project,
                "output_dir": os.path.abspath(os.path.expanduser(output_dir)) if output_dir else None,
                "parallel": bool(data.get("parallel", True)),
            }
            if custom:
                try:
                    payload["lock"] = take_lock(project)
                except (ValueError, OSError) as e:
                    JOBS.pop(job_id, None)
                    return self._json({"errors": [str(e)]}, 409)
            if renaming or changing_data:
                remember_used(project, sel, prefix if renaming else "", updates if changing_data else [])
            threading.Thread(target=run_job, args=(job_id, payload), daemon=True).start()
            return self._json({"job": job_id})

        if p == "/api/open-folder":
            data = self._read_json()
            job = JOBS.get(data.get("job"))
            if not job or job.get("status") != "done":
                return self._json({"error": "unknown job"}, 404)
            try:
                open_folder(job["summary"]["output_dir"])
                return self._json({"ok": True})
            except Exception as e:
                return self._json({"error": str(e)}, 500)

        self._json({"error": MISMATCH_TEXT}, 404)


def _setup_log():
    """A small log in the user's app-data folder (no window shows errors in the .exe)."""
    base = os.environ.get("LOCALAPPDATA") or os.path.join(os.path.expanduser("~"), ".local", "share")
    folder = os.path.join(base, "BulkFileGenerator")
    log = logging.getLogger("bulkgen")
    log.setLevel(logging.INFO)
    try:
        os.makedirs(folder, exist_ok=True)
        h = RotatingFileHandler(os.path.join(folder, "app.log"), maxBytes=500_000, backupCount=1, encoding="utf-8")
        h.setFormatter(logging.Formatter("%(asctime)s %(levelname)s %(message)s"))
        log.addHandler(h)
    except OSError:
        log.addHandler(logging.NullHandler())
    return log, os.path.join(folder, "app.log")


LOG, LOG_PATH = _setup_log()


def batch_running():
    return any(j.get("status") in ("queued", "running") for j in JOBS.values())


# ---------------------------------------------------------------- the app window
class WindowApi:
    """What the page can call inside the app window (window.pywebview.api.*)."""

    def __init__(self):
        self._window = None
        self._quitting = False
        self._parts = os.path.join(UPLOAD_DIR, "_parts")

    def request(self, method, path, headers=None, body=None, part=None):
        headers = dict(headers or {})
        if part:                                            # a template sent in pieces
            src = os.path.join(self._parts, os.path.basename(str(part)))
            headers["Content-Length"] = str(os.path.getsize(src))
            stream = open(src, "rb")
        else:
            data = (body or "").encode("utf-8")
            headers["Content-Length"] = str(len(data))
            stream = io.BytesIO(data)
        try:
            req = Request(str(method).upper(), str(path), headers, stream)
            if req.command == "GET":
                req._safely(req._get)
            else:
                req._safely(req._post)
        finally:
            stream.close()
            if part:
                try:
                    os.remove(os.path.join(self._parts, os.path.basename(str(part))))
                except OSError:
                    pass
        return {"status": req.status, "body": req.body.decode("utf-8", "replace")}

    def upload_part(self, part, data, first=False):
        """Receives the chosen template in pieces (base64), so a large file never has to
        travel to Python in one go."""
        os.makedirs(self._parts, exist_ok=True)
        path = os.path.join(self._parts, os.path.basename(str(part)))
        with open(path, "wb" if first else "ab") as f:
            f.write(base64.b64decode(data))
        size = os.path.getsize(path)
        if size > MAX_UPLOAD_BYTES:
            os.remove(path)
            return {"error": "File is larger than 100 MB."}
        return {"size": size}

    def save_zip(self, job_id):
        """Asks where to save the batch as a .zip, then saves it there."""
        job = JOBS.get(str(job_id))
        if not job or job.get("status") != "done":
            return {"error": "Nothing to save yet."}
        try:
            import webview
            picked = self._window.create_file_dialog(webview.SAVE_DIALOG, save_filename=job["zip_name"],
                                                     file_types=("ZIP files (*.zip)",))
        except Exception as e:
            return {"error": f"Couldn't open the Save dialog: {e}"}
        if not picked:
            return {"cancelled": True}
        target = picked if isinstance(picked, str) else picked[0]
        if not target.lower().endswith(".zip"):
            target += ".zip"
        try:
            shutil.copyfile(job_zip(job), target)
        except OSError as e:
            return {"error": f"Couldn't save the .zip: {e}"}
        return {"saved": target}

    def save_text(self, filename, text):
        """Asks where to save a small text file (saved settings, logs), then saves it there."""
        try:
            import webview
            picked = self._window.create_file_dialog(webview.SAVE_DIALOG, save_filename=os.path.basename(str(filename)),
                                                     file_types=("JSON files (*.json)",))
        except Exception as e:
            return {"error": f"Couldn't open the Save dialog: {e}"}
        if not picked:
            return {"cancelled": True}
        target = picked if isinstance(picked, str) else picked[0]
        if not target.lower().endswith(".json"):
            target += ".json"
        try:
            with open(target, "w", encoding="utf-8") as f:
                f.write(str(text))
        except OSError as e:
            return {"error": f"Couldn't save the file: {e}"}
        return {"saved": target}

    def quit(self):
        self._quitting = True                  # the page already asked about a running batch
        if self._window is not None:
            threading.Timer(0.3, self._window.destroy).start()
        return {"ok": True}


def _message_box(title, text):
    if sys.platform.startswith("win"):
        try:
            import ctypes
            ctypes.windll.user32.MessageBoxW(None, text, title, 0x10)
            return
        except Exception:
            pass
    print(f"{title}: {text}")


def webview2_installed():
    """True when Windows has Microsoft Edge WebView2 Runtime, False when it doesn't, None when it
    can't be told (not Windows)."""
    if not sys.platform.startswith("win"):
        return None
    try:
        import winreg
    except ImportError:
        return None
    key = r"Microsoft\EdgeUpdate\Clients\{F3017226-FE2A-4295-8BDF-00C3A9A7E4C5}"
    for hive, path in ((winreg.HKEY_LOCAL_MACHINE, "SOFTWARE\\WOW6432Node\\" + key),
                       (winreg.HKEY_LOCAL_MACHINE, "SOFTWARE\\" + key),
                       (winreg.HKEY_CURRENT_USER, "Software\\" + key)):
        try:
            with winreg.OpenKey(hive, path) as k:
                version = str(winreg.QueryValueEx(k, "pv")[0] or "")
                if version and version != "0.0.0.0":
                    return True
        except OSError:
            continue
    return False


def run_in_window():
    """Shows the page in the app's own window (Microsoft Edge WebView2 inside the app).
    The page talks to Python directly; no web server is started and no port is opened."""
    import webview
    api = WindowApi()
    window = webview.create_window(APP_NAME, html=page_html(), js_api=api, width=1180, height=920,
                                   min_size=(720, 600), text_select=True)
    api._window = window

    def closing():
        if api._quitting or not batch_running():
            return True
        try:
            return bool(window.create_confirmation_dialog(
                "Quit the app?", "A batch is still running. If you close the app now, it stops part way. Close anyway?"))
        except Exception:
            return True

    window.events.closing += closing
    LOG.info("started %s in its own window (engine %s)", APP_NAME, getattr(be, "ENGINE_VERSION", "?"))
    storage = os.path.join(os.environ.get("LOCALAPPDATA") or os.path.expanduser("~"), "BulkFileGenerator", "window")
    os.makedirs(storage, exist_ok=True)
    webview.start(gui="edgechromium" if sys.platform.startswith("win") else None,
                  private_mode=False, storage_path=storage)


def self_check(report_path):
    """Used by the automatic build check: answers one request from the page the same way the
    window does, loads the window component (on Windows also its .NET and WebView2 parts),
    writes the result to report_path and quits. No window opens."""
    result = {"ok": False}
    try:
        answer = WindowApi().request("GET", "/api/config")
        result["config"] = answer["status"] == 200 and "projects" in json.loads(answer["body"])
        import webview  # noqa: F401
        if sys.platform.startswith("win"):
            result["webview2"] = webview2_installed()
            import importlib
            importlib.import_module("webview.platforms.winforms")   # loads the .NET bridge and WebView2 parts
        result["window"] = True
        result["ok"] = bool(result["config"])
    except Exception as e:
        result["error"] = f"{type(e).__name__}: {e}"
    with open(report_path, "w", encoding="utf-8") as f:
        json.dump(result, f)
    if not result["ok"]:
        sys.exit(1)


def main():
    use_shared_folder(load_config())
    mismatch = engine_mismatch()
    if mismatch:
        print("WARNING: " + mismatch)
    try:
        if os.environ.get("BULKGEN_SELF_CHECK"):
            self_check(os.environ["BULKGEN_SELF_CHECK"])
            return
        try:
            import webview  # noqa: F401
        except ImportError:
            _message_box(APP_NAME, "The app's window component (pywebview) is missing. "
                                   "Run build_exe.bat again, or from source: pip install -r requirements.txt")
            return
        try:
            run_in_window()
        except Exception as e:
            LOG.error("the app window could not start: %s", traceback.format_exc())
            reason = f"{type(e).__name__}: {e}".strip()
            if len(reason) > 400:
                reason = reason[:400] + "…"
            if webview2_installed() is False:
                text = ("The app window could not start: Microsoft Edge WebView2 Runtime isn't installed on this "
                        "computer. Ask IT to install it (Microsoft's free Evergreen WebView2 Runtime).")
            else:
                text = ("The app window could not start.\n\n" + reason +
                        "\n\nWebView2 is installed, so the .exe may be missing part of its window component: "
                        "build it again with build_exe.bat.")
            _message_box(APP_NAME, f"{text}\n\nDetails are in {LOG_PATH}")
    finally:
        LOG.info("stopped")
        shutil.rmtree(UPLOAD_DIR, ignore_errors=True)


if __name__ == "__main__":
    multiprocessing.freeze_support()   # required for multiprocessing inside a .exe
    main()

"""
make_bundle.py - run by build_exe.bat before PyInstaller.

Turns config.json (the project list) and ui.html (the page) into _bundled.py, which
PyInstaller compiles into the .exe. People using the .exe then have no .json, .html or
.py files to see or edit - not next to the .exe and not in Windows' temporary folder.

To change the projects: edit config.json in this folder, then run build_exe.bat again.
"""
import json
import os
import shutil
import struct
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
CONFIG = os.path.join(HERE, "config.json")
UI = os.path.join(HERE, "ui.html")
ICON = os.path.join(HERE, "app.ico")
OUT = os.path.join(HERE, "_bundled.py")

DEFAULT = {
    "projects": ["Netpay"],
    "tasks": {
        "Create new bulk files": {"extensions": [".xlsx", ".xls", ".txt", ".csv"], "kind": "create"},
        "Update file names / column data": {"extensions": [".xlsx", ".xls", ".txt", ".csv"], "kind": "update"},
    },
}


# ---------------------------------------------------------------- the app's icon
def _icon_ok(path):
    """True if path is a readable Windows .ico that PyInstaller can use."""
    try:
        with open(path, "rb") as f:
            d = f.read()
        reserved, kind, count = struct.unpack("<HHH", d[:6])
        if reserved != 0 or kind != 1 or not 0 < count < 64:
            return False
        for i in range(count):
            size, offset = struct.unpack("<II", d[6 + 16 * i + 8:6 + 16 * i + 16])
            if offset + size > len(d) or size < 40:
                return False
            head = d[offset:offset + 8]
            if head != b"\x89PNG\r\n\x1a\n" and struct.unpack("<I", head[:4])[0] not in (12, 40, 52, 56, 108, 124):
                return False
        return True
    except (OSError, struct.error):
        return False


def _draw_icon(n):
    """The app icon (green tile, two white pages) as n x n RGBA rows, drawn with 4x4 smoothing."""
    green, white = (33, 115, 70), (255, 255, 255)

    def rrect(x, y, x0, y0, x1, y1, r):
        if not (x0 <= x <= x1 and y0 <= y <= y1):
            return False
        cx = min(max(x, x0 + r), x1 - r)
        cy = min(max(y, y0 + r), y1 - r)
        return (x - cx) ** 2 + (y - cy) ** 2 <= r * r

    def colour(x, y):                      # x, y in 0..256
        if not rrect(x, y, 0, 0, 256, 256, 56):
            return None
        if rrect(x, y, 56, 40, 160, 180, 12):                       # front page
            for top in (72, 100, 128):
                if 78 <= x <= 140 and top <= y <= top + 10:
                    return green
            return white
        if rrect(x, y, 88, 66, 194, 204, 14) and not rrect(x, y, 98, 76, 184, 194, 6):
            return white                                            # back page outline
        return green

    rows = []
    step = 256 / n
    for j in range(n):
        row = []
        for i in range(n):
            r = g = b = a = 0
            for sy in range(4):
                for sx in range(4):
                    c = colour((i + (sx + 0.5) / 4) * step, (j + (sy + 0.5) / 4) * step)
                    if c:
                        r += c[0]; g += c[1]; b += c[2]; a += 1
            row.append((r // a, g // a, b // a, a * 255 // 16) if a else (0, 0, 0, 0))
        rows.append(row)
    return rows


def write_icon(path):
    """Writes a classic (uncompressed) .ico with 16, 24, 32, 48 and 256 pixel images."""
    images = []
    for n in (16, 24, 32, 48, 256):
        rows = _draw_icon(n)
        pixels = b"".join(bytes((b, g, r, a)) for row in reversed(rows) for r, g, b, a in row)
        mask_row = ((n + 31) // 32) * 4
        header = struct.pack("<IiiHHIIiiII", 40, n, 2 * n, 1, 32, 0, len(pixels) + mask_row * n, 0, 0, 0, 0)
        images.append((n, header + pixels + b"\0" * (mask_row * n)))
    out = struct.pack("<HHH", 0, 1, len(images))
    offset = 6 + 16 * len(images)
    for n, data in images:
        out += struct.pack("<BBBBHHII", n % 256, n % 256, 0, 0, 1, 32, len(data), offset)
        offset += len(data)
    with open(path, "wb") as f:
        f.write(out + b"".join(d for _, d in images))


def main():
    if not _icon_ok(ICON):
        if os.path.exists(ICON):
            # keep the unusable file for reference instead of silently replacing it
            shutil.move(ICON, ICON + ".not-an-icon")
            print("app.ico is not a valid Windows icon (renamed to app.ico.not-an-icon) - drawing the default one...")
        else:
            print("app.ico is missing - drawing the default one...")
        write_icon(ICON)
    if not os.path.exists(CONFIG):
        # First build with this version: reuse the project list from the old .exe's folder if present.
        old = os.path.join(HERE, "dist", "config.json")
        if os.path.exists(old):
            shutil.copyfile(old, CONFIG)
            print(f"Using the project list from {old}")
        else:
            with open(CONFIG, "w", encoding="utf-8") as f:
                json.dump(DEFAULT, f, indent=2)
            print("Created config.json with the default project list.")
    try:
        with open(CONFIG, "r", encoding="utf-8") as f:
            config = json.load(f)
    except ValueError as e:
        sys.exit(f"config.json is not valid: {e}\nFix it (e.g. a missing comma or quote) and build again.")
    projects = config.get("projects")
    if not isinstance(projects, list) or not projects or not all(isinstance(p, str) and p.strip() for p in projects):
        sys.exit('config.json needs a "projects" list with at least one name, e.g. "projects": ["Netpay"]')
    with open(UI, "r", encoding="utf-8") as f:
        page = f.read()
    with open(OUT, "w", encoding="ascii") as f:
        f.write("# Generated by make_bundle.py at build time. Do not edit: edit config.json / ui.html and build again.\n")
        f.write(f"CONFIG = {ascii(config)}\n")
        f.write(f"UI_HTML = {ascii(page)}\n")
    print(f"Packed into the app: projects {', '.join(projects)}; the page ({len(page):,} characters).")


if __name__ == "__main__":
    main()

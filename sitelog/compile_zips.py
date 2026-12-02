#!/usr/bin/env python3
"""Merge Site Log ZIPs into one Excel report.

Usage:
    python compile_zips.py zips_folder_or_files... [-o Report.xlsx] [--per-sheet 4] [--order walk|tag]

Needs:  pip install openpyxl pillow
"""
import argparse, glob, io, json, os, re, sys, zipfile
from openpyxl import Workbook
from openpyxl.drawing.image import Image
from openpyxl.drawing.spreadsheet_drawing import OneCellAnchor, AnchorMarker
from openpyxl.drawing.xdr import XDRPositiveSize2D
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

EMU = 9525
COL_PX = round(57.86 * 7 + 5)
ROW_PT = 221.25
ROW_PX = ROW_PT * 96 / 72
thin = Side(style="thin")
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)
YELLOW = PatternFill("solid", fgColor="FFFF00")
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)


def lv_num(l):
    if l.isdigit(): return int(l)
    if l == "Roof": return 999
    m = re.fullmatch(r"B(\d+)", l, re.I)
    return -int(m.group(1)) if m else 0


def ordinal(n):
    return f"{n}{'th' if 10 <= n % 100 <= 20 else {1:'st',2:'nd',3:'rd'}.get(n % 10,'th')}"


def lv_name(l):
    return ordinal(int(l)) if l.isdigit() else l


def natural(s):
    return [int(t) if t.isdigit() else t.lower() for t in re.split(r"(\d+)", s)]


def load(paths):
    files = []
    for p in paths:
        files += sorted(glob.glob(os.path.join(p, "*.zip"))) if os.path.isdir(p) else [p]
    seen, entries = set(), []
    for f in files:
        try:
            z = zipfile.ZipFile(f)
            data = json.loads(z.read("data.json"))
            if data.get("app") != "sitelog": raise ValueError("not a Site Log ZIP")
        except Exception as e:
            print(f"skipped {f}: {e}"); continue
        added = dupes = 0
        for e in data["entries"]:
            if e["id"] in seen: dupes += 1; continue
            seen.add(e["id"])
            e["_photos"] = [(z.read(p["file"]), p["w"], p["h"]) for p in e["photos"] if p["file"] in z.namelist()]
            e["_src"] = os.path.basename(f)
            entries.append(e); added += 1
        print(f"{os.path.basename(f)}: {added} entries" + (f", {dupes} duplicates skipped" if dupes else ""))
    return entries


def status(e):
    return ", ".join([*e["defects"], e["remark"]] if e["remark"] else e["defects"]).upper()


def grille(e):
    return "—" if e["grille"] == "n/a" else f"Outlet grille {e['grille']}"


def build(entries, out, per, order):
    key = (lambda e: (-lv_num(e["level"]), natural(e["tag"]))) if order == "tag" else (lambda e: (-lv_num(e["level"]), e["created"]))
    entries.sort(key=key)
    levels = list(dict.fromkeys(e["level"] for e in entries))
    wb = Workbook(); wb.remove(wb.active)
    for i in range(0, len(levels), per):
        ls = levels[i:i + per]
        name = (lv_name(ls[0]) if len(ls) == 1 else f"{lv_name(ls[0])}-{lv_name(ls[-1])}") + " Floor Status"
        ws = wb.create_sheet(name[:31])
        rows = [e for e in entries if e["level"] in ls]
        n_ph = max(2, *(len(e["_photos"]) for e in rows))
        for col, w in zip("ABCDEF", [4.29, 24.71, 13, 17.57, 28, 16.14]): ws.column_dimensions[col].width = w
        pic_cols = [chr(71 + k) for k in range(n_ph)]
        for c in pic_cols: ws.column_dimensions[c].width = 57.86
        ws.row_dimensions[1].height, ws.row_dimensions[2].height = 86.25, 78.75
        for rng in ["B1:B2", "C1:D2", "E1:E2", "F1:F2"] + [f"{c}1:{c}2" for c in pic_cols]: ws.merge_cells(rng)
        for addr, text in [("B1", "Location "), ("C1", "AHU & FCU STATUS"), ("E1", "Power Turn on "), ("F1", "Outlet Grille")] + [(f"{c}1", "Picture") for c in pic_cols]:
            ws[addr] = text
        for row in ws["B1:" + pic_cols[-1] + "2"]:
            for c in row:
                c.font = Font(name="Aptos Narrow", size=16, bold=True); c.fill = YELLOW; c.alignment = CENTER; c.border = BORDER
        r = 3
        for e in rows:
            ws.row_dimensions[r].height = ROW_PT
            ws.merge_cells(f"C{r}:D{r}")
            vals = {"B": ("Level " + e["level"] if e["level"].isdigit() else e["level"], 14), "C": (e["tag"], 12), "E": (status(e), 11), "F": (grille(e), 11)}
            for col in "BCDEF" + "".join(pic_cols):
                c = ws[f"{col}{r}"]; c.border = BORDER; c.alignment = CENTER
                if col in vals: c.value, c.font = vals[col][0], Font(name="Aptos Narrow", size=vals[col][1])
            for k, (buf, w, h) in enumerate(e["_photos"]):
                s = min((COL_PX - 10) / w, (ROW_PX - 10) / h)
                iw, ih = round(w * s), round(h * s)
                img = Image(io.BytesIO(buf)); img.width, img.height = iw, ih
                img.anchor = OneCellAnchor(
                    _from=AnchorMarker(col=6 + k, colOff=round((COL_PX - iw) / 2 * EMU), row=r - 1, rowOff=round((ROW_PX - ih) / 2 * EMU)),
                    ext=XDRPositiveSize2D(iw * EMU, ih * EMU))
                ws.add_image(img)
            r += 1
    wb.save(out)
    print(f"saved {out}: {len(entries)} entries, {sum(len(e['_photos']) for e in entries)} photos, {len(wb.sheetnames)} sheet(s)")


if __name__ == "__main__":
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("inputs", nargs="+", help="ZIP files and/or folders containing ZIPs")
    ap.add_argument("-o", "--out", default="Site_Visit_Report.xlsx")
    ap.add_argument("--per-sheet", type=int, default=4, help="levels per sheet (default 4)")
    ap.add_argument("--order", choices=["walk", "tag"], default="walk", help="order within a level")
    a = ap.parse_args()
    es = load(a.inputs)
    if not es: sys.exit("no entries found")
    build(es, a.out, max(1, a.per_sheet), a.order)

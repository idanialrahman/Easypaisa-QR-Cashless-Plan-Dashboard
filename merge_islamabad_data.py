"""
Islamabad Plan Data - area sheets ka data "Data" sheet (table "isb") mein merge karne ka script.

Ye Excel ko khud use karta hai (win32com), is liye slicers, pivots, Dashboard aur
formatting bilkul safe rehte hain (openpyxl se save karne par slicers/dashboard udh jate hain).

Zaroori:
    * Windows + Microsoft Excel installed
    * pip install pywin32
    * Script chalane se pehle Excel band ho (Task Manager mein koi EXCEL.EXE na ho)

Kaise chalana hai (cmd):
    cd /d "<file wale folder ka path>"
    python merge_islamabad_data.py --dry-run        (sirf report, file change nahi hoti)
    python merge_islamabad_data.py                   (asal merge)

Doosra file naam ya Date ke saath:
    python merge_islamabad_data.py "Islamabad Plan Data.xlsx"
    python merge_islamabad_data.py --date 2026-12-18      (naye rows ki Date column mein ye date)

Kya karta hai:
    * Har area sheet (Pivots / Dashboard / Data ke ilawa) ke rows "Data" sheet ke neeche add karta hai
    * Seller Code pehle se Data mein ho to skip (duplicate nahi banta)
    * Area = sheet ka naam, Team Lead = BDO Code se, ASM = Area se (sirf jab Data mein
      pehle se ek hi match ho; naye area ka ASM neeche AREA_ASM mein likh sakte hain)
    * Status wali formula naye rows mein bhi lag jati hai, table "isb" bara ho jata hai,
      pivots refresh hote hain
    * Chalane se pehle file ka backup banta hai
"""

import argparse
import os
import re
import shutil
import sys
from datetime import datetime

DEFAULT_FILE = "Islamabad Plan Data.xlsx"      # <- file ka naam yahan badal sakte hain
DATA_SHEET = "Data"
SKIP_SHEETS = {"pivots", "dashboard", "data"}   # in sheets ko area sheet na samjha jaye

# Area sheet ka column  ->  Data sheet ka column   (naam ka case/space ignore hota hai)
COLUMN_MAP = {
    "Seller Code": "Seller code",
    "Till Number": "KPI Till",
    "Bdo Code with Name": "BDOCode",
    "MSISDN": "EasypaisaAccountNumber",
    "Business Name": "Business Name",
    "Printing Requirment": "Type",
    "Assign to BDO": "BDO",
}
KEY_COLUMN = "Seller Code"        # duplicate check isi se hoga
RAW_KEY = COLUMN_MAP[KEY_COLUMN]
TEXT_COLUMNS = ["Seller code", "BDOCode", "EasypaisaAccountNumber", "KPI Till"]  # text hi rahen

# Area sheet ke column ke doosre spelling (e.g. naye sheets mein "Requirement" likha hai)
SOURCE_ALIASES = {"Printing Requirment": ["Printing Requirement"]}

# Naye area ka ASM / naye BDO ka Team Lead yahan likh den (Data mein pehle se na ho to):
#   AREA_ASM = {"Bani Gala": "Muhammad Riyasat"}
#   BDO_TEAM_LEAD = {"NI076": "Raja Asad Iqbal"}
AREA_ASM = {}
BDO_TEAM_LEAD = {}


# ----------------------------------------------------------------------------- helpers
def norm(text):
    return re.sub(r"[^a-z0-9]", "", str(text).lower()) if text is not None else ""


def norm_key(value):
    """123, '123 ', 123.0 sab same samjhe jayen."""
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    return str(value).strip().upper()


def clean(value):
    if isinstance(value, str):
        value = value.strip()
        return value if value != "" else None
    return value


def to_text(value):
    """Number aaye to bhi text bana do (MSISDN / Till / codes text hi rehne chahiye)."""
    value = clean(value)
    if value is None:
        return None
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    return str(value)


def find_header(rows, must_have, max_scan=15):
    for i, row in enumerate(rows[:max_scan]):
        headers = {norm(v): j for j, v in enumerate(row) if v not in (None, "") and norm(v)}
        if norm(must_have) in headers:
            return i, headers
    return None, None


def as_rows(value2):
    """COM Value2 (tuple of tuples ya single value) ko list of lists mein badalta hai."""
    if value2 is None:
        return []
    if not isinstance(value2, tuple):
        return [[value2]]
    return [list(r) if isinstance(r, tuple) else [r] for r in value2]


# ----------------------------------------------------------------------------- core logic
def build_new_rows(sheets, data_headers, existing, tl_map, asm_map, date_value=None):
    """
    sheets        : [(sheet_title, rows)]   rows = list of lists (area sheet ki saari rows)
    data_headers  : [Data sheet ke header names]  (order mein)
    existing      : set of seller codes jo Data mein pehle se hain (update hota rehta hai)
    Returns (new_rows, per_sheet_report, missing_tl, missing_asm)
    """
    col_index = {norm(h): i for i, h in enumerate(data_headers)}
    n = len(data_headers)
    for needed in list(COLUMN_MAP.values()) + ["Area", "Team Lead", "ASM", "Date"]:
        if norm(needed) not in col_index:
            print(f'WARNING: Data mein "{needed}" column nahi mila, usay skip kiya jayega.')

    new_rows, report = [], []
    missing_tl = missing_asm = 0
    no_tl_codes, no_asm_areas = set(), set()

    for title, rows in sheets:
        hr, headers = find_header(rows, KEY_COLUMN)
        if hr is None:
            report.append((title, None, None, f'"{KEY_COLUMN}" column nahi mila, sheet skip'))
            continue
        src = {}
        for name in COLUMN_MAP:
            for cand in [name] + SOURCE_ALIASES.get(name, []):
                if norm(cand) in headers:
                    src[name] = headers[norm(cand)]
                    break
        area = title.strip()
        added = skipped = 0

        for row in rows[hr + 1:]:
            def cell(name):
                j = src.get(name)
                return row[j] if j is not None and j < len(row) else None

            seller = norm_key(cell(KEY_COLUMN))
            if not seller:
                continue                      # khali row
            if seller in existing:
                skipped += 1
                continue

            out = [None] * n
            for src_name, raw_name in COLUMN_MAP.items():
                idx = col_index.get(norm(raw_name))
                if idx is None or src_name not in src:
                    continue
                v = cell(src_name)
                out[idx] = to_text(v) if raw_name in TEXT_COLUMNS else clean(v)

            if col_index.get("area") is not None:
                out[col_index["area"]] = area
            if date_value is not None and col_index.get("date") is not None:
                out[col_index["date"]] = date_value

            bdo_code = norm_key(out[col_index["bdocode"]]) if col_index.get("bdocode") is not None else ""
            if col_index.get("teamlead") is not None:
                tl = BDO_TEAM_LEAD.get(bdo_code) or tl_map.get(bdo_code)
                out[col_index["teamlead"]] = tl
                if tl is None:
                    missing_tl += 1
                    no_tl_codes.add(bdo_code)
            if col_index.get("asm") is not None:
                asm = AREA_ASM.get(area) or asm_map.get(area.lower())
                out[col_index["asm"]] = asm
                if asm is None:
                    missing_asm += 1
                    no_asm_areas.add(area)

            existing.add(seller)              # dusri sheet mein wahi code dobara add na ho
            new_rows.append(out)
            added += 1
        report.append((title, added, skipped, ""))

    return new_rows, report, (missing_tl, sorted(no_tl_codes)), (missing_asm, sorted(no_asm_areas))


def unique_map(pairs):
    """{key: value} sirf wahan jahan ek hi (non-empty) value ho."""
    seen = {}
    for k, v in pairs:
        if k and v not in (None, ""):
            seen.setdefault(k, set()).add(v)
    return {k: next(iter(v)) for k, v in seen.items() if len(v) == 1}


# ----------------------------------------------------------------------------- main
def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("file", nargs="?", default=DEFAULT_FILE)
    ap.add_argument("--dry-run", action="store_true")
    ap.add_argument("--date", help="naye rows ki Date column ke liye, format YYYY-MM-DD")
    args = ap.parse_args()

    path = os.path.abspath(args.file)
    if not os.path.isfile(path) and os.path.isfile(path + ".xlsx"):
        path += ".xlsx"                         # naam .xlsx ke bagair diya ho to bhi chalega
    if not os.path.isfile(path):
        sys.exit(f"ERROR: File nahi mili: {path}\nFolder mein dir *.xlsx chala kar asli naam dekhein.")
    date_value = datetime.strptime(args.date, "%Y-%m-%d") if args.date else None

    import win32com.client as win32        # yahan import taake missing hone par saaf error aaye

    if not args.dry_run:
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        base, ext = os.path.splitext(path)
        backup = f"{base}_backup_{stamp}{ext}"
        shutil.copy2(path, backup)
        print(f"Backup bana: {os.path.basename(backup)}\n")

    excel = win32.DispatchEx("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False
    excel.ScreenUpdating = False
    wb = None
    try:
        wb = excel.Workbooks.Open(path)
        if wb.ReadOnly and not args.dry_run:
            sys.exit("ERROR: File read-only khuli hai - ye kisi aur Excel mein khuli hui hai.\n"
                     "Saari Excel band karein (Task Manager mein EXCEL.EXE bhi) aur dobara chalayen.")

        data_ws = None
        for ws in wb.Worksheets:
            if norm(ws.Name) == norm(DATA_SHEET):
                data_ws = ws
        if data_ws is None:
            sys.exit(f'ERROR: "{DATA_SHEET}" sheet nahi mili.')
        if data_ws.ListObjects.Count < 1:
            sys.exit(f'ERROR: "{DATA_SHEET}" sheet mein table nahi mila.')
        lo = data_ws.ListObjects(1)

        headers = [str(h).strip() if h is not None else "" for h in as_rows(lo.HeaderRowRange.Value2)[0]]
        body = as_rows(lo.DataBodyRange.Value2)
        col = {norm(h): i for i, h in enumerate(headers)}
        key_i, bdo_i = col[norm(RAW_KEY)], col["bdocode"]
        tl_i, asm_i, area_i = col["teamlead"], col["asm"], col["area"]

        existing = {norm_key(r[key_i]) for r in body if norm_key(r[key_i])}
        tl_map = unique_map((norm_key(r[bdo_i]), clean(r[tl_i])) for r in body)
        asm_map = unique_map((str(r[area_i]).strip().lower() if r[area_i] else "", clean(r[asm_i])) for r in body)
        print(f'Table "{lo.Name}" mein pehle se {len(existing)} seller codes hain.\n')

        sheets = []
        for ws in wb.Worksheets:
            if norm(ws.Name) in SKIP_SHEETS or ws.Name.strip().lower() in SKIP_SHEETS:
                continue
            sheets.append((ws.Name, as_rows(ws.UsedRange.Value2)))

        new_rows, report, miss_tl, miss_asm = build_new_rows(
            sheets, headers, existing, tl_map, asm_map, date_value)

        for title, added, skipped, note in report:
            if note:
                print(f"[{title}] {note}")
            elif added or skipped:
                print(f"[{title}] naye add: {added} | pehle se maujood (skip): {skipped}")
        print(f"\nKul naye rows: {len(new_rows)}")
        if new_rows:
            if miss_tl[0]:
                print(f"Team Lead khali rahega: {miss_tl[0]} rows (BDO codes: {', '.join(miss_tl[1])})")
            if miss_asm[0]:
                print(f"ASM khali rahega: {miss_asm[0]} rows (areas: {', '.join(miss_asm[1])})")
            if miss_tl[0] or miss_asm[0]:
                print("  -> Inhein bharna ho to script ke upar BDO_TEAM_LEAD / AREA_ASM mein likh dein.")

        if args.dry_run:
            print("(dry-run) File change nahi ki gayi.")
            return
        if not new_rows:
            print("Koi naya data nahi mila. File mein koi change nahi hua.")
            return

        # ---- Data sheet mein likho ----
        n_cols = len(headers)
        first_row = lo.Range.Row
        start = first_row + lo.Range.Rows.Count
        end = start + len(new_rows) - 1
        last_body_row = start - 1

        status_col = col.get("status")
        status_formula = None
        if status_col is not None:
            f = data_ws.Cells(last_body_row, status_col + 1).FormulaR1C1
            if isinstance(f, str) and f.startswith("="):
                status_formula = f

        target = data_ws.Range(data_ws.Cells(start, 1), data_ws.Cells(end, n_cols))
        data_ws.Range(data_ws.Cells(last_body_row, 1), data_ws.Cells(last_body_row, n_cols)).Copy()
        target.PasteSpecial(-4122)                 # sirf formatting (xlPasteFormats)
        excel.CutCopyMode = False
        for name in TEXT_COLUMNS:
            j = col.get(norm(name))
            if j is not None:
                data_ws.Range(data_ws.Cells(start, j + 1), data_ws.Cells(end, j + 1)).NumberFormat = "@"

        target.Value2 = tuple(tuple(r) for r in new_rows)
        if status_formula:
            data_ws.Range(data_ws.Cells(start, status_col + 1),
                          data_ws.Cells(end, status_col + 1)).FormulaR1C1 = status_formula

        lo.Resize(data_ws.Range(data_ws.Cells(first_row, 1), data_ws.Cells(end, n_cols)))
        print(f'Table "{lo.Name}" ab {lo.Range.Rows.Count - 1} rows ka ho gaya.')

        try:
            wb.RefreshAll()
            excel.CalculateUntilAsyncQueriesDone()
        except Exception as e:                     # refresh fail ho to bhi data save ho jaye
            print(f"Note: pivots refresh nahi ho sake ({e}); file kholne par khud refresh ho jayenge.")

        before = (os.path.getmtime(path), os.path.getsize(path))
        wb.Save()
        after = (os.path.getmtime(path), os.path.getsize(path))
        if after == before:
            sys.exit("ERROR: Save ke baad file disk par change nahi hui! File kisi aur jagah khuli ho sakti hai.")
        print(f"\nDone. File save ho gayi: {path}")
    finally:
        if wb is not None:
            wb.Close(SaveChanges=False)
        excel.Quit()


if __name__ == "__main__":
    main()

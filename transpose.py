#!/usr/bin/env python3
"""Convert the inspection CSV to Excel and add the derived columns.

Usage:
  python transpose.py "2021 DATA.csv" "Area of Responsibility.csv" [--key-col MIMIR_EQUIP_ID]

Output: "2021 DATA.xlsx" (same base name as the CSV), plus a list of rows
that need review printed to the console.
"""
import argparse
import csv
import re
import sys
from pathlib import Path

import zipfile
from xml.sax.saxutils import escape

try:
    from openpyxl import load_workbook
except ImportError:  # openpyxl not installed; only .csv lookups work then
    load_workbook = None


def col_letter(i):
    s = ""
    i += 1
    while i:
        i, r = divmod(i - 1, 26)
        s = chr(65 + r) + s
    return s


def write_xlsx(path, rows):
    """Minimal .xlsx writer (all cells stored as text) using only the stdlib."""
    out = []
    for r, row in enumerate(rows, start=1):
        cells = "".join(
            f'<c r="{col_letter(c)}{r}" t="inlineStr"><is><t xml:space="preserve">'
            f"{escape(str(v))}</t></is></c>" for c, v in enumerate(row))
        out.append(f'<row r="{r}">{cells}</row>')
    sheet = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
             '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
             f'<sheetData>{"".join(out)}</sheetData></worksheet>')
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml",
            '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/>'
            '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
            '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>')
        z.writestr("_rels/.rels",
            '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>')
        z.writestr("xl/workbook.xml",
            '<?xml version="1.0" encoding="UTF-8"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>')
        z.writestr("xl/_rels/workbook.xml.rels",
            '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>')
        z.writestr("xl/worksheets/sheet1.xml", sheet)

HEADERS = ["Area", "InspectID", "Clock", "Date", "Path"]
# 6-column layout: FIRSTARCHIVEDATE (date/time stamp) replaces Date for all date rules
HEADERS_ARCHIVE = ["Area", "InspectID", "Clock", "Date", "FIRSTARCHIVEDATE", "Path"]
NEW_COLS = ["EquipID", "ResponseArea", "InspectionID", "CreateDate", "View", "Filename"]
LOOKUP_VALUE_COL = "AREA_OF_RESPONSIBILITY_CL"
EXCLUDE = "ZZZZ"  # rows containing this text in any column are dropped


def load_lookup(path, key_col):
    if str(path).lower().endswith(".csv"):
        f = open(path, newline="", encoding="utf-8-sig")
        rows = iter(csv.reader(f))
    else:
        if load_workbook is None:
            sys.exit('openpyxl needed for .xlsx lookup; use a .csv')
        ws = load_workbook(path, read_only=True, data_only=True).active
        rows = ws.iter_rows(values_only=True)
    header = [str(h).strip() if h is not None else "" for h in next(rows)]
    if LOOKUP_VALUE_COL not in header:
        sys.exit(f"{LOOKUP_VALUE_COL} not found in lookup headers: {header}")
    vi = header.index(LOOKUP_VALUE_COL)
    if key_col:
        if key_col not in header:
            sys.exit(f"--key-col {key_col} not in lookup headers: {header}")
        ki = header.index(key_col)
    else:
        ki = 0  # default: first column
    out = {}
    for r in rows:
        if r[ki] is not None:
            out.setdefault(str(r[ki]).strip().upper(), r[vi])
    return out


def equip_id(area):
    # text after the first ">"; any further ">" is removed ("4955>>8-B5" -> "8-B5")
    return area.split(">", 1)[1].replace(">", "").strip() if ">" in area else area.strip()


DATE_VALUE = re.compile(r"\d{4}[/-]\d{1,2}[/-]\d{1,2}|\d{1,2}[/-]\d{1,2}[/-](?:\d{4}|\d{2})")


def date_has_no_id(date):
    # True when the Date column holds a date (2016/02/25, 2021/10/2, 1/3/2022), NULL or blank
    v = date.strip()
    return not v or v.upper() == "NULL" or bool(DATE_VALUE.fullmatch(v))


def date_value_year(date):
    """Year of a date held in the Date column, or None if Date is not a date
    (NULL, blank or an ID). 2016/02/25, 2021/10/2 -> first part; 1/3/2022 -> last part;
    5/8/21 -> 2021."""
    v = date.strip()
    if not DATE_VALUE.fullmatch(v):
        return None
    parts = re.split(r"[/-]", v)
    y = parts[0] if len(parts[0]) == 4 else parts[-1]
    return y if len(y) == 4 else "20" + y


def clean_inspect(s):
    return s.replace("`", ".").replace("'", ".").replace('"', "")


def create_date_from_date(date):
    # Date column "yyyy-mm-dd" -> "yyyymmdd"; NULL / non-date -> ""
    m = re.fullmatch(r"(\d{4})-(\d{2})-(\d{2})", date.strip())
    return "".join(m.groups()) if m else ""


def create_date(path):
    # first ten characters of Path, e.g. "2021\\08\\10" -> "20210810"
    m = re.fullmatch(r"(\d{4})[\\/](\d{2})[\\/](\d{2})", path.strip()[:10])
    return "".join(m.groups()) if m else ""


def view(s):
    # accepts "6:00", "12;30", a time followed by a note ("06:00 / RESHOT"),
    # and a range ("12:00-06:00") -> first clock position is used
    m = re.match(r"(\d{1,2})[:;](\d{2})(?:\s|-|$)", s.strip())
    return f"{int(m.group(1)):02d}{m.group(2)}" if m else ""


def drop_old_duplicates(rows, col=-1, date_col=3, min_year=2020, key=None):
    """For Filenames that occur more than once, keep only the row(s) with the most
    recent Date, and only if that Date is in min_year or later. Rows with a
    unique Filename are always kept. A NULL or non-date Date never qualifies."""
    from collections import Counter, defaultdict

    def valid_date(r):
        d = r[date_col].strip()[:10]  # date part of a date/time stamp
        return d if re.fullmatch(r"\d{4}-\d{2}-\d{2}", d) and int(d[:4]) >= min_year else None

    key = key or (lambda r: r[col])
    counts = Counter(key(r) for r in rows[1:])
    latest = defaultdict(str)
    for r in rows[1:]:
        d = valid_date(r)
        if counts[key(r)] > 1 and d and d > latest[key(r)]:
            latest[key(r)] = d
    kept, dropped = [rows[0]], []
    for r in rows[1:]:
        if counts[key(r)] == 1 or (valid_date(r) and valid_date(r) == latest[key(r)]):
            kept.append(r)
        else:
            dropped.append(r)
    return kept, dropped


def drop_later_duplicates(rows, col=-1):
    """Keep the first row (source order) for each Filename; drop the rest."""
    seen, kept, dropped = set(), [rows[0]], []
    for r in rows[1:]:
        (dropped if r[col] in seen else kept).append(r)
        seen.add(r[col])
    return kept, dropped


def number_duplicates(rows, col=-1):
    """Append _1, _2, ... (in row order) to every Filename that occurs more than once."""
    from collections import Counter
    counts = Counter(r[col] for r in rows[1:])
    taken = set(counts)
    seq = Counter()
    for r in rows[1:]:
        base = r[col]
        if counts[base] > 1:
            while True:
                seq[base] += 1
                new = f"{base}_{seq[base]}"
                if new not in taken:
                    break
            taken.add(new)
            r[col] = new


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("csv_file")
    ap.add_argument("lookup_xlsx")
    ap.add_argument("--date-source", choices=["path", "date"], default="path",
                    help="CreateDate from first 10 chars of Path (default) or from the Date column")
    ap.add_argument("--output", default=None, help="output .xlsx name (default: CSV name with .xlsx)")
    ap.add_argument("--year", default=None,
                    help="keep only rows whose Date is in this year "
                         "(default: the 4-digit year in the CSV file name; '' to disable)")
    ap.add_argument("--equip-source", choices=["area", "date", "auto"], default="area",
                    help="EquipID from the Area column (default), from the Date column, or "
                         "auto: Area when Date holds a date/NULL, otherwise Date")
    ap.add_argument("--date-year-filter", action="store_true",
                    help="also remove rows whose Date column holds a date outside the file year "
                         "(NULL and non-date values are kept)")
    ap.add_argument("--number-dups", action="store_true",
                    help="keep repeated Filenames and number them _1, _2, ... instead of removing them")
    ap.add_argument("--key-col", default="MIMIR_EQUIP_ID", help="lookup column holding the equipment id")
    a = ap.parse_args()
    if a.year is None:
        m = re.search(r"(?<!\d)((?:19|20)\d{2})(?!\d)", Path(a.csv_file).name)
        if not m:
            sys.exit(f"No year found in file name {a.csv_file!r}; pass --year YYYY (or --year '' to disable)")
        a.year = m.group(1)

    lookup = load_lookup(a.lookup_xlsx, a.key_col)
    with open(a.csv_file, newline="", encoding="utf-8-sig") as f:
        first = next(csv.reader(f), [])
    archive = len(first) >= 6          # Area, InspectID, Clock, Date, FIRSTARCHIVEDATE, Path
    ncols = 6 if archive else 5
    rule_col = 4 if archive else 3     # column used for the year filter and latest-date rules
    headers = HEADERS_ARCHIVE if archive else HEADERS
    all_rows = [headers + NEW_COLS]
    review = []

    with open(a.csv_file, newline="", encoding="utf-8-sig") as f:
        excluded = 0
        test_rows = 0
        wrong_year = 0
        wrong_date_year = 0
        seen_paths = set()
        dup_paths = 0
        bad_clock = []
        for n, row in enumerate(csv.reader(f), start=1):
            row = (row + [""] * ncols)[:ncols]
            if any(EXCLUDE in v.upper() for v in row):
                excluded += 1
                continue
            if "TEST" in row[0].upper() or "TEST" in row[1].upper():  # Area or InspectID contains Test (any case)
                test_rows += 1
                continue
            if a.year and not row[rule_col].strip().startswith(f"{a.year}-"):
                wrong_year += 1
                continue
            if a.date_year_filter and a.year and date_value_year(row[3]) not in (None, a.year):
                wrong_date_year += 1
                continue
            area, insp, clock, date, path = row[0], row[1], row[2], row[3], row[-1]
            use_date = a.equip_source == "date" or (a.equip_source == "auto" and not date_has_no_id(date))
            eid = equip_id(date if use_date else area)
            resp = lookup.get(eid.upper(), "")
            matched = bool(resp)
            resp = resp or "MISC"
            if resp.strip().upper() == "NORTH":
                resp = "North Assets"
            iid = clean_inspect(insp)
            if archive:   # CreateDate (and Filename date) from FIRSTARCHIVEDATE date part
                cd = create_date_from_date(row[4].strip()[:10])
            elif a.date_source == "path":
                cd = create_date(path)
            else:
                cd = create_date_from_date(date)
            vw = view(clock)
            if not vw:
                bad_clock.append(row)
                continue
            pkey = path.strip().upper()
            if pkey in seen_paths:  # keep only the first row for each Path
                dup_paths += 1
                continue
            seen_paths.add(pkey)
            fn = "_".join([eid, iid, cd, vw]).replace('"', "").replace("/", "-")
            fn = fn.replace("*", "").replace(":", "")
            all_rows.append(row + [eid, resp, iid, cd, vw, fn])
            problems = [k for k, v in (("no EquipID", eid), ("no lookup match (MISC)", matched),
                                       ("bad date", cd), ("bad time", vw)) if not v]
            if problems:
                review.append((len(all_rows), ", ".join(problems), area, clock, date))

    out = Path(a.output) if a.output else Path(a.csv_file).with_suffix(".xlsx")
    numbered = 0
    if a.number_dups:
        # keep every row; repeated Filenames get _1, _2, ... in source order
        from collections import Counter
        numbered = sum(n for n in Counter(r[-1] for r in all_rows[1:]).values() if n > 1)
        old_dups, later_dups = [], []
        number_duplicates(all_rows)
    elif a.date_source == "date":
        # Filename contains the Date, so group records of the same item
        # (EquipID + InspectionID + View) across dates and keep the latest.
        o = ncols  # derived columns start after the source columns
        all_rows, old_dups = drop_old_duplicates(
            all_rows, date_col=rule_col,
            key=lambda r: (r[o].upper(), r[o + 2].upper(), r[o + 4]))
    else:
        all_rows, old_dups = drop_old_duplicates(all_rows, date_col=rule_col)
    if a.number_dups:
        pass
    elif a.date_source == "path":
        # remaining duplicate Filenames (ties on the latest date): keep the first row only
        all_rows, later_dups = drop_later_duplicates(all_rows)
    else:
        later_dups = []
        number_duplicates(all_rows)
    for r in all_rows[1:]:  # extension goes last, after any _1, _2 numbering
        r[-1] += ".dcm"
    write_xlsx(out, all_rows)
    print(f"Wrote {out} ({len(all_rows) - 1} rows, {excluded} rows containing {EXCLUDE} removed, {test_rows} rows with Test in Area or InspectID removed, {wrong_year} rows with {headers[rule_col]} not in {a.year} removed, {wrong_date_year} rows with a Date value not in {a.year} removed, {len(bad_clock)} rows with invalid Clock removed, {dup_paths} rows with duplicate Path removed, {len(old_dups)} duplicate-Filename rows removed (not the most recent 2020+ date), {len(later_dups)} repeated Filename rows removed (first kept), {numbered} rows numbered _1, _2, ...)")
    for r in bad_clock:
        print("  removed (invalid Clock): " + " | ".join(r))
    print(f"{len(review)} rows need review:")
    for r in review[:200]:
        print("  row %d: %s | %s | %s | %s" % r)


if __name__ == "__main__":
    main()

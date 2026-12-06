# Inspection Data Transpose – Requirements

## Purpose
Convert the inspection source CSV into an Excel workbook with derived columns, including a Filename to use when renaming files and reorganizing the folder structure.

## Inputs
| File | Format | Notes |
|---|---|---|
| Source data (e.g. `2021 DATA.csv`) | CSV, no header row, 5 columns | One row per inspection image |
| Area of Responsibility (`Area of Responsibility.csv`) | CSV with header | Columns `MIMIR_EQUIP_ID`, `AREA_OF_RESPONSIBILITY_CL` |

## Output
- An Excel file with the same base name as the source CSV (e.g. `2021 DATA.xlsx`).
- A review list (`review.txt`) summarizing excluded rows and rows assigned MISC.

## Steps

### 1. Convert to Excel
Save the source CSV as an Excel workbook with the same file name.

### 2. Column headings
Add these headings to the five source columns, in order:
`Area`, `InspectID`, `Clock`, `Date`, `Path`

### 3. Row exclusions
Remove a row from the output if any of the following is true:
1. Any column contains the text `ZZZZ` (any capitalization).
2. `Clock` does not contain a valid time (see step 8).
3. The `Path` is the same as a row already kept (duplicate source file). Only the first row for each Path is kept.

Rows where `Date` is `NULL` are **kept**; CreateDate comes from Path, so they still get a valid date.

The source CSV is not modified; rows are only left out of the Excel output.

### 4. EquipID
- If `Area` contains `>`, take the characters after the first `>`.
  Example: `FIELD>14-PWI/SWI` → `14-PWI/SWI`
- If there is no `>`, copy `Area` as is.
  Example: `WI 8` → `WI 8`

### 5. ResponseArea
- Look up `EquipID` in `MIMIR_EQUIP_ID` of the Area of Responsibility file and return `AREA_OF_RESPONSIBILITY_CL`.
- Matching is exact but not case sensitive.
- If there is no match, enter `MISC`.

### 6. InspectionID
From `InspectID`:
- Replace each `` ` `` (backtick) and `'` (apostrophe) with `.`
- Remove each `"`
Example: `003+78,029`00"-NP` → `003+78,029.00-NP`

### 7. CreateDate
- Take the first ten characters of `Path` (format `yyyy\mm\dd`) and format as `yyyymmdd`.
  Example: `2021\08\10\GC3_GC3\6073099.dcm` → `20210810`
- The `Date` column is not used for CreateDate or any derived column.

### 8. View
- From `Clock`, format the time as `hhmm` with a leading zero.
  Examples: `6:00` → `0600`, `12:00` → `1200`, `10:30` → `1030`
- A time followed by a note is accepted; the note is ignored.
  Example: `06:00 / RESHOT` → `0600`
- A `;` typed in place of `:` is accepted. Example: `12;30` → `1230`
- A range uses the first clock position. Example: `12:00-06:00` → `1200`
- Anything else (e.g. a person's name, `Hilcorp`) is invalid and the row is excluded (step 3).

### 9. Filename
1. Join `EquipID`, `InspectionID`, `CreateDate` and `View` with `_`.
   Example: `2410KE_133_20210810_0600`
2. Make the name file-system safe (Filename column only; EquipID and InspectionID columns keep the original values):
   - Remove `"`
   - Replace `/` with `-`
3. If the same Filename occurs more than once, keep only the row(s) with the **most recent `Date`**, and only if that Date is in **2020 or later**. All other rows in the group are removed. Rows with `Date` = NULL (or not a date) in a duplicate group are removed. Rows with a unique Filename are always kept, whatever their Date. If no row in a duplicate group is 2020 or later, the whole group is removed.
4. If the same Filename still occurs more than once, add `_1`, `_2`, … to the end of every occurrence, numbered in row order. Unique Filenames are not changed.
   Example: `XF-21_D-405A.17D-GW_20210105_1100_1`, `XF-21_D-405A.17D-GW_20210105_1100_2`

## Output columns (in order)
`Area`, `InspectID`, `Clock`, `Date`, `Path`, `EquipID`, `ResponseArea`, `InspectionID`, `CreateDate`, `View`, `Filename`

## Results for 2021 DATA
| Item | Count |
|---|---|
| Source rows | 12,846 |
| Excluded – contains ZZZZ | 111 |
| Excluded – invalid Clock | 8 |
| Excluded – duplicate Path (6 `.tar` files repeated) | 90 |
| Excluded – duplicate Filename, not the most recent 2020+ Date | 5,823 |
| Duplicate Filename groups removed entirely (no 2020+ row) | 127 groups / 576 rows |
| Output rows | 6,814 |
| Rows kept with Date = NULL (unique Filename) | 562 |
| ResponseArea PBW / PBE / NORTH / MISC | 3,668 / 1,068 / 27 / 2,051 |
| Filenames with a duplicate sequence number (ties on the most recent Date) | 309 rows / 148 groups |
| Unique Filenames | 6,814 (all) |
| Unique Paths | 6,814 (all) |

## Decisions (review)
1. EquipIDs not found in the Area of Responsibility file stay as **MISC**; no lookup additions.
2. Rows with a NULL Date are **kept**.
3. `+`, `,`, spaces and `&` are **allowed** in Filename.
4. Duplicate Filenames are numbered `_1`, `_2`, … in source-row order (no Path file number).
5. Rows with a duplicate Path are **excluded**; the first row for each Path is kept.
6. A Clock range such as `12:00-06:00` uses the **first** clock position.
7. For duplicate Filenames, only the row(s) with the **most recent Date (2020 or later)** are kept.
8. If several rows tie on the most recent Date, **all tied rows are kept** and numbered `_1`, `_2`, ….
9. Duplicate Filename groups with **no** row dated 2020 or later are **removed completely** (127 groups / 576 rows in 2021 DATA).

# Inspection Data Transpose – Requirements

## Purpose
Convert the inspection source CSV into an Excel workbook with derived columns, including a Filename to use when renaming files and reorganizing the folder structure.

## Inputs
| File | Format | Notes |
|---|---|---|
| Source data (e.g. `2021 DATA.csv`) | CSV, no header row, 5 columns | One row per inspection image |
| Area of Responsibility (`Area of Responsibility.csv`) | CSV with header | Columns `MIMIR_EQUIP_ID`, `AREA_OF_RESPONSIBILITY_CL` |

### FIRSTARCHIVEDATE layout (test)
A source file may have 6 columns: `Area`, `InspectID`, `Clock`, `Date`, `FIRSTARCHIVEDATE`, `Path` (e.g. `2021 FIRSTARCHIVEDATE DATA.csv`). The script detects this automatically. In this layout:
- The **date part** of `FIRSTARCHIVEDATE` (`2021-08-10 17:29:44.397` → `2021-08-10`) is used in place of `Date` for the year filter and the most-recent-date rules. The time is ignored.
- `Date` and `FIRSTARCHIVEDATE` are both kept in the output as they appear in the source.
- **CreateDate** (and therefore the date in the Filename) comes from the date part of `FIRSTARCHIVEDATE`, formatted `yyyymmdd` (`2021-08-10 17:29:44.397` → `20210810`). `Path` is not used for the date in this layout.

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
1a. `Area` or `InspectID` contains `Test` (any capitalization, e.g. `TEST`, `test`, `TEST1`, `TEST>SHOTS`).
2. `Date` is not in the **year in the source file name** (e.g. `2021 DATA.csv` → keep only 2021; `2020 DATA.csv` → keep only 2020). This includes `Date` = NULL. If the file name has no year, the script stops and asks for one (`--year`).
3. `Clock` does not contain a valid time (see step 8).
4. The `Path` is the same as a row already kept (duplicate source file). Only the first row for each Path is kept.

CreateDate still comes from Path (step 7); `Date` is only used for the year filter and the duplicate rules.

The source CSV is not modified; rows are only left out of the Excel output.

### 4. EquipID
- If `Area` contains `>`, take the characters after the first `>`.
  Example: `FIELD>14-PWI/SWI` → `14-PWI/SWI`
- Any further `>` after the first is removed.
  Example: `4955>>8"-B5.3-NGL-62` → `8"-B5.3-NGL-62` (the `"` is then removed from the Filename)
- If there is no `>`, copy `Area` as is.
  Example: `WI 8` → `WI 8`

### 5. ResponseArea
- Look up `EquipID` in `MIMIR_EQUIP_ID` of the Area of Responsibility file and return `AREA_OF_RESPONSIBILITY_CL`.
- Matching is exact but not case sensitive.
- If there is no match, enter `MISC`.
- If the result is `NORTH`, enter `North Assets`.

### 6. InspectionID
From `InspectID`:
- Replace each `` ` `` (backtick) and `'` (apostrophe) with `.`
- Remove each `"`
Example: `003+78,029`00"-NP` → `003+78,029.00-NP`

### 7. CreateDate
- Take the first ten characters of `Path` (format `yyyy\mm\dd`) and format as `yyyymmdd`.
  Example: `2021\08\10\GC3_GC3\6073099.dcm` → `20210810`
- The `Date` column is not used for CreateDate.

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
   - Remove every `*` (e.g. `**-16-10951` → `-16-10951`)
   - Remove every `:`
   - Add `.dcm` to the end (after any `_1`, `_2` number, e.g. `K-74_450MW.14.16.D_20220806_0300_1.dcm`)
3. If the same Filename occurs more than once, keep only the row(s) with the **most recent `Date`**, and only if that Date is in **2020 or later**. All other rows in the group are removed. Rows with `Date` = NULL (or not a date) in a duplicate group are removed. Rows with a unique Filename are always kept, whatever their Date. If no row in a duplicate group is 2020 or later, the whole group is removed.
4. If the same Filename still occurs more than once (rows tied on the most recent Date), keep the **first** row in source order and remove the others. No sequence numbers are added.

## Output columns (in order)
`Area`, `InspectID`, `Clock`, `Date`, `Path`, `EquipID`, `ResponseArea`, `InspectionID`, `CreateDate`, `View`, `Filename`

## Results for 2021 DATA
| Item | Count |
|---|---|
| Source rows | 12,846 |
| Excluded – contains ZZZZ | 111 |
| Excluded – Date not in 2021 (incl. NULL) | 6,499 |
| Excluded – invalid Clock | 2 |
| Excluded – duplicate Path | 0 |
| Excluded – duplicate Filename, not the most recent Date | 151 |
| Excluded – repeated Filename after date rule (first kept) | 161 |
| Output rows | 5,922 |
| ResponseArea PBW / PBE / NORTH / MISC | 3,460 / 860 / 7 / 1,595 |
| Unique Filenames | 5,922 (all) |
| Unique Paths | 5,922 (all) |

## Decisions (review)
1. EquipIDs not found in the Area of Responsibility file stay as **MISC**; no lookup additions.
2. Only rows whose Date year matches the **year in the file name** are kept; rows with a NULL Date are **removed**.
3. `+`, `,`, spaces and `&` are **allowed** in Filename.
4. Duplicate Filenames are not numbered; only the first row is kept (see #8).
5. Rows with a duplicate Path are **excluded**; the first row for each Path is kept.
6. A Clock range such as `12:00-06:00` uses the **first** clock position.
7. For duplicate Filenames, only the row(s) with the **most recent Date (2020 or later)** are kept.
8. If several rows tie on the most recent Date, only the **first** row (source order) is kept; no sequence numbers.
9. Duplicate Filename groups with **no** row dated 2020 or later are **removed completely** (no longer applies in practice, since only 2021 rows remain).

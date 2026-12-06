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
2. `Date` is `NULL`.
3. `Clock` does not contain a valid time (see step 8).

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
- The `Date` column is not used for CreateDate (it is only used for the NULL exclusion in step 3).

### 8. View
- From `Clock`, format the time as `hhmm` with a leading zero.
  Examples: `6:00` → `0600`, `12:00` → `1200`, `10:30` → `1030`
- A time followed by a note is accepted; the note is ignored.
  Example: `06:00 / RESHOT` → `0600`
- A `;` typed in place of `:` is accepted. Example: `12;30` → `1230`
- Anything else (e.g. a person's name, `Hilcorp`) is invalid and the row is excluded (step 3).

### 9. Filename
1. Join `EquipID`, `InspectionID`, `CreateDate` and `View` with `_`.
   Example: `2410KE_133_20210810_0600`
2. Make the name file-system safe (Filename column only; EquipID and InspectionID columns keep the original values):
   - Remove `"`
   - Replace `/` with `-`
3. If the same Filename occurs more than once, add `_1`, `_2`, … to the end of every occurrence, numbered in row order. Unique Filenames are not changed.
   Example: `XF-21_D-405A.17D-GW_20210105_1100_1`, `XF-21_D-405A.17D-GW_20210105_1100_2`

## Output columns (in order)
`Area`, `InspectID`, `Clock`, `Date`, `Path`, `EquipID`, `ResponseArea`, `InspectionID`, `CreateDate`, `View`, `Filename`

## Results for 2021 DATA
| Item | Count |
|---|---|
| Source rows | 12,846 |
| Excluded – contains ZZZZ | 111 |
| Excluded – Date is NULL | 932 |
| Excluded – invalid Clock | 3 |
| Output rows | 11,800 |
| ResponseArea PBW / PBE / NORTH / MISC | 5,399 / 4,063 / 9 / 2,329 |
| Filenames with a duplicate sequence number | 6,747 |
| Unique Filenames | 11,800 (all) |

## Open items for review
1. **MISC assignments:** EquipIDs not found in the Area of Responsibility file are set to MISC (largest: `07-SWI-ABDN`, `PO-1101-KF4`, `FS1-BKP6-10034`, `FS3-BKP6-377`). Should any be added to the lookup?
2. **NULL Date exclusion:** CreateDate now comes from Path, so the 932 NULL-Date rows could be kept. Confirm they should still be excluded.
3. **Other characters in Filename:** `+`, `,`, spaces and `&` are allowed by Windows and are left in. Confirm this is acceptable for the target system.
4. **Duplicate numbering:** numbers follow source-row order, so they change if the source order changes. An alternative is to append the file number from Path (e.g. `_6073099`).
5. **Path file numbers:** some source rows share the same Path (e.g. `.tar` files), so several Filenames can point to one source file.

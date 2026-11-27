# Sample data

| File | What it shows |
|---|---|
| `test_semicolon.csv` | Semicolon-separated CSV with French day-period words (`MATIN`, `NUIT`) next to the date, decimal commas (`101,5`), a blank row, a two-digit year (`4-6-25 7:00`), a row with no time, and repeated timestamps. |
| `test_multisheet.xlsx` | A workbook with five sheets (`Juin_2025`, `Mai_Juin_2026`, `Autres_tags`, `Native`, `Troisieme`), to try the sheet selection in step 1. |

Try `test_semicolon.csv` with the default column settings (date in column A, time in column B, first data row 2, tags from column C, names in row 1).
Expected: 6 timestamps, 2 tag columns, 3 duplicate values (moved to `..._duplicates_N` files) and 1 identical repeat merged.

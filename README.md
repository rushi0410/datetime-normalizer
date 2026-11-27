# Datetime Normalizer

Real-world plant and lab exports write dates and times in many different ways: `02-06-2025 MATIN`, `4-6-25 7:00`, `6/2/2025 1:00 PM`,
Excel date serials, separate date and time columns, and so on. This tool reads a spreadsheet or CSV, finds **every distinct way the
timestamp is written**, lets you confirm how each one should be read, and writes clean files where **every timestamp is `DD-MM-YYYY HH:mm:ss`**,
sorted in time order, with tag values stored as real numbers.

It is a small local web app (a Python helper plus a browser page). It is built for **multi-GB files**: the source is streamed once, rows are parked in a
temporary SQLite file on disk and the output is written row by row, so memory use stays small. **Your data never leaves your computer.**

![Step 3: confirming how each date format should be read](docs/screenshot-3-formats.png)

## Features

- Reads `.xlsx`, `.xlsm` and `.csv` (comma, semicolon or tab separated), any number of sheets, with an instant preview even for huge workbooks.
- Date and time in **separate columns** or **one column**; typed Excel dates, Excel serial numbers and text are all handled.
- Detects each distinct format ("pattern") in the data and shows an example, the number of rows and what it will become. You choose the order (Day-Month-Year, Month-Day-Year or Year-Month-Day) per pattern, and the tool tells you if some rows do not fit the chosen order.
- Extra words next to the date (such as `MATIN` / `NUIT`) and AM/PM markers are understood.
- Output as **Excel** (`.xlsx`, values stored as real numbers, continuing on extra sheets past Excel's row limit) or **CSV** (no row limit).
- **Duplicates are not lost**: when a timestamp appears more than once, the extra values are moved to `..._duplicates_N` files; identical repeats are merged.
- Tag cells that hold text are left empty, except limit values like `>400` or `<200`, which keep the number (400, 200). Decimal commas (`101,5`) are understood.
- **Skipped rows** (rows whose date cannot be read) are listed so nothing disappears silently.
- Progress bar with rows/s and time left, and a *Cancel* button.

## Install and run

### Windows (no Python needed)

Download `datetime-normalizer-<version>-windows.zip` from the [latest release](../../releases/latest), unzip it and double-click **`DatetimeNormalizer.exe`**.
Keep the console window open; your browser opens the app. Windows may show a SmartScreen warning because the file is not code-signed (*More info → Run anyway*).

### With Python (Windows / macOS / Linux)

Download `datetime-normalizer-<version>.zip` from the [latest release](../../releases/latest) (or clone the repo).

```bash
pip install -r requirements.txt   # just openpyxl
python dt_helper.py
```

or double-click `run.bat` (Windows) / run `./run.sh` (macOS, Linux); these install `openpyxl` on first use. The app opens at <http://127.0.0.1:8766>.
Press `Ctrl+C` in the terminal to quit.

Options: `--port 9000` (first port to try; the next 19 are tried if it is busy) and `--no-browser`.

## How to use

1. **Upload data**: choose a file, or paste the path of a file already on your computer (best for files over 1 GB; it starts straight away because nothing has to be copied).
   Pick the sheets to include and check the preview.
2. **Columns**: tell it where the date, the time (or choose *One column holds both*), the first data row, the first tag column and the row with the tag names are
   (a letter such as `C` or a number such as `3`; use row `0` if there are no tag names). The same layout applies to every selected sheet. Press **Read the file**.
3. **Confirm formats**: every way the timestamp is written is listed with an example and the result. Set the date order for each one and, if a pattern is not a real date, skip it. Choose Excel or CSV and press **Build files**.
4. **Download**: you get the number of timestamps, tag columns, duplicate values, merged repeats, skipped rows, limit values and text cells, and a table of files to download one by one or as a `.zip`.

### Output files

| File | Content |
|---|---|
| `<name>_normalized.xlsx` (or `.csv`) | One row per timestamp in time order: `DD-MM-YYYY HH:mm:ss` plus one column per tag. |
| `<name>_duplicates_N.xlsx` | The 2nd, 3rd, … value found for a timestamp, with the source sheet and row. |

Temporary working files are kept in your system temp folder under `dt_normalizer_work`.

## Samples

[`samples/`](samples) contains a semicolon CSV with mixed date formats and a multi-sheet workbook ([details](samples/README.md)).

## Security and privacy

- The helper listens on `127.0.0.1` only and rejects requests whose `Host` or `Origin` is not the local address.
- Nothing is uploaded anywhere; the uploaded copy and the working database are kept in the system temp folder.

## Troubleshooting

- **"Lost contact with dt_helper.py"**: the helper was closed; start it again.
- **Dates are read the wrong way round (e.g. 02-06 as February 6)**: change the date order for that pattern in step 3. The *Check* column tells you when the chosen order makes some rows impossible dates.
- **Some rows are skipped**: they are listed at the end with their sheet and row; fix them in the source or adjust the column settings.
- **Very large file is slow to open**: use *Open this file* with its path instead of uploading it.
- Set the environment variable `DT_SLOW_READER=1` to force the general (slower, more tolerant) openpyxl reader instead of the fast streaming one.

## Contributing

Issues and pull requests are welcome.

## License

[MIT](LICENSE) © 2026 Rushikesh Amale

# CleanSheet · Free CSV and Excel cleaner

Clean up a contact list, attendance sheet or sales export in your browser. Remove duplicate rows, trim extra spaces and download a clean copy. Your spreadsheet stays on your device.

**[Try the interactive demo](https://adityaa2109.github.io/CleanSheet/?demo=1)** · [Clean your own file](https://adityaa2109.github.io/CleanSheet/) · [Download for offline use](https://github.com/adityaa2109/CleanSheet/archive/refs/heads/main.zip)

[![The sample goes from 8 rows to 6. Quick clean trims Anaya’s name, removes a duplicate and a blank row, and keeps the zeros in ID 00017.](docs/cleansheet.png)](https://adityaa2109.github.io/CleanSheet/?demo=1)

## Try it with a sample contact list

1. [Open the demo](https://adityaa2109.github.io/CleanSheet/?demo=1) and select **Quick clean**. The example goes from 8 rows and 8 columns to 6 rows and 7 columns.
2. Check the result. Five cells were trimmed. One duplicate, one blank row and one unnamed empty column were removed. The first ID is still `00017`.
3. Select **Undo** once to bring everything back, or download a **CSV** or **XLSX** copy.

If CleanSheet saves you time, **star this repository on GitHub**. To show someone how it works, choose **Copy demo link** in the app. It shares the sample, even when your own file is open.

## Clean your own spreadsheet

1. Drop one CSV or XLSX file onto the page or select **Choose file**. For a workbook with several sheets, pick one to clean.
2. Check the file name and counts. Row 1 contains the headers. The preview shows up to 100 data rows. Tools and downloads use the entire selected sheet.
3. Pick **Quick clean** or use individual tools. The result tells you what changed. **Undo** reverses up to eight recent actions. **Reset** restores the original sheet.
4. Choose **CSV** or **XLSX**. For example, `contacts.xlsx` becomes `contacts-cleaned.xlsx`. Download before switching sheets, leaving the page or reloading.

**For phone numbers or IDs with leading zeros, choose XLSX.** CleanSheet writes every Excel cell as text. A spreadsheet program may guess types when opening CSV files, even when the original CSV text contains all the zeros.

## What each tool does

| Tool | Effect |
| --- | --- |
| Quick clean | Trims spaces, removes blank rows and unnamed empty columns, then keeps the first of matching rows. Undo reverses all three steps together. Date conversion and header renaming stay separate. |
| Trim spaces | Removes surrounding whitespace on each line and reduces repeated spaces. Preserves line breaks. Includes headers. |
| Remove duplicates | Compares whole rows exactly, including case and whitespace. Keeps the first occurrence. |
| Remove empty data | Removes rows with no values, plus columns with neither a header nor any values. Trim first if a cell only contains spaces. |
| Clean column names | Converts names to lowercase with underscores. Preserves Unicode letters, marks and numbers. A blank in position 3 becomes `column_3`. Repeats get suffixes such as `_2`. |
| Format dates | Converts only selected columns to `YYYY-MM-DD`. Asks how to interpret ambiguous dates. Lists current row numbers for invalid values and leaves them unchanged. |

For example, `03/04/2026` becomes `2026-04-03` with day first and `2026-03-04` with month first. The choice applies to ambiguous entries in that operation. Unambiguous entries such as `31/01/2026` and `12/25/2026` can coexist. Text dates need a four-digit year and consistent slash, dot or hyphen separators. Calendar arithmetic and Excel serial dates avoid time-zone conversions.

## Privacy and data safety

- The page reads local files in browser memory. CleanSheet does not upload files, log cell values, set cookies or use analytics. Only the theme preference is saved when the browser permits it. Copy demo link writes the public sample URL to the clipboard only when you request it. The hosting provider receives ordinary page requests when the hosted version is opened.
- HTML-like input is displayed as text. Formula cells are never evaluated by the app. For XLSX imports, cached results are preferred. A formula with no saved result is shown as text when available.
- CSV exports use UTF-8 with a byte order mark (BOM), quoted fields and comma separators. Potential formula prefixes receive a leading apostrophe in the download. Ordinary signed numbers are preserved. This precaution changes the exported text of flagged cells and does not guarantee how other software will interpret a later re-save.
- XLSX exports contain one sheet named **Cleaned**. They do not preserve formatting, live formulas, comments, charts, other sheets or original cell types. Exporting as text also protects values that start with an equals sign.
- Existing Excel rounding cannot be reversed. If a CSV encoding warning appears, export a new UTF-8 CSV from the original application.

## Run locally

Download and extract the full ZIP, then open `index.html`. Keep the folders together. There is no server, installation or build step. The sample button uses an embedded copy of [sample-messy.csv](sample-messy.csv) so it works without a server. The sample contains invented data and a literal `=2+3` example. Use a text editor to inspect the raw file.

To work with Git, run these commands and open `index.html` in your browser.

```sh
git clone https://github.com/adityaa2109/CleanSheet.git
cd CleanSheet
```

- `index.html` contains the controls and dialogs. `style.css` defines the layout, light and dark themes, and keyboard focus styles.
- `data.js` handles reading, cleaning, undo history and export. `script.js` handles user actions and preview rendering.
- The `vendor` folder contains local, pinned copies of [Papa Parse 5.5.3](https://github.com/mholt/PapaParse/tree/5.5.3) and [SheetJS CE 0.20.3](https://cdn.sheetjs.com/xlsx-0.20.3/package/dist/xlsx.full.min.js). Their [MIT](vendor/PapaParse-LICENSE.txt) and [Apache 2.0](vendor/SheetJS-LICENSE.txt) licenses are included. No CDN requests are made at runtime.

## Limits and test coverage

| Limit | Maximum |
| --- | ---: |
| Input file size | 10,000,000 bytes |
| Data rows per sheet | 50,000 |
| Columns | 200 |
| Rectangular cells, including headers | 500,000 |
| Declared expanded XLSX size | 32,000,000 bytes |
| XLSX archive entries | 4,096 |
| Characters per cell when exporting XLSX | 32,767 |

All limits apply together. Split larger tables before loading. Memory and speed vary by device. A large file can briefly pause the browser while it is processed.

The automated checks include a 10 MB CSV with 50,000 data rows, over-limit tables, two-sheet workbooks, formula-like text, long IDs, invalid dates and export round trips. The suite passed under UTC, Asia/Kolkata, America/Los_Angeles and Pacific/Auckland. Chrome desktop checks covered the sample, workbook selection, downloads and simulated widths of 320, 390 and 480 pixels. The downloaded files were read back programmatically.

Physical phones, other browser engines and native Excel or LibreOffice opening have not been independently verified. See [testing instructions](docs/TESTING.md) to repeat the checks.

## Known limitations

Only UTF-8 CSV and unprotected XLSX files are supported. The separator is inferred from comma, semicolon and tab. Check unusual exports in the preview. Short rows are padded with blanks so extra fields in longer rows survive. Blank header labels in the preview are visual hints. They are only renamed by the column tool. Dates stored as month names, timestamps or two-digit years are left unchanged. The app handles one file and one worksheet at a time.

## Deploy to GitHub Pages

Keep the files in the repository root. In **Settings → Pages**, select **Deploy from a branch**, then **main** and **/(root)**. Save and wait for the Pages deployment to succeed. Open the reported URL and test the sample and both downloads. The included `.nojekyll` file keeps the site static.

## Contribute

[Report an issue](https://github.com/adityaa2109/CleanSheet/issues) with the browser, steps, expected result and actual result. Use invented examples and never attach confidential data. To propose a change, create a branch, run the checks below with Node.js 20 or newer, and open a pull request. Node is optional for running the website.

```sh
git switch -c improve-cleaning
node --test tests/regression.cjs
git diff --check
```

Possible future improvements include a manual separator override, additional date formats and larger-file processing in a background worker.

[MIT License](LICENSE) · CleanSheet contributors

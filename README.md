# CleanSheet

Office exports often contain duplicate rows, inconsistent dates and extra spaces.
CleanSheet aims to make these problems easy to fix in the browser without formulas.

**Day 1 of 7 — layout and local file selection.** You can select, replace and
remove a file. The table is an empty illustration. Reading rows, choosing sheets,
cleaning, undo, reset and downloads are scheduled for later days.

## Run it

1. Extract the ZIP. Keep the files together and open `index.html` in your browser.
   No installation, server or build command is needed for this version.
2. Choose **Try sample data**, select a CSV or XLSX with **Choose file**, or drop
   one file onto the dotted area.
3. Check the file name, type and size. Use **Change file** to replace it or
   **Remove file** (×) to clear the selection. The original file stays untouched.
4. Use the moon or sun button to switch themes. Use Tab to move between controls
   and Enter or Space to activate a focused button.

## How the code works

- `index.html` defines the sections, labels and buttons.
- `style.css` starts with the small screen layout. Media queries change it when
  there is room for two columns. Colour variables define the two themes.
- `script.js` sends every selection through the same checks. It keeps the current
  file until a replacement passes. The browser reads at most the first 4,096
  bytes for preliminary checks. File names appear as plain text.
- `sample-messy.csv` contains invented records. The JavaScript includes a copy so
  the button also works when the browser cannot read neighbouring local files.
  Keep both copies in sync. Inspect the original CSV in a text editor to see
  leading zeros, repeated headers, Hindi and Marathi text, and the literal
  formula example `=2+3`. A spreadsheet editor may evaluate that example.

## Privacy

CleanSheet runs in the current tab. The app sends no file data over the network,
writes no cookies and includes no analytics. It keeps a temporary reference to
the chosen file and saves only the theme preference, if browser settings allow.
Removing the file or reloading the page clears the selection.

## Day 1 tests

| Action | Expected result |
| --- | --- |
| Open the page without a network connection. Use Tab and Enter on Try sample data. | A visible focus ring appears. The selected file is sample-messy.csv. |
| Use Change file to select a small CSV. Cancel a second choice. | The CSV stays selected. |
| Drop one unprotected XLSX saved by Excel. | Its name, type, size and a warning about rounded numbers appear. |
| Drop a text file, two files together, an empty CSV or a file over 10 MB. | A relevant message appears and the previous file remains selected. |
| Remove the file and select it again. | The first screen returns, then the selection appears again. |
| Change theme and reload. | The selection clears. The theme remains if storage is allowed. |
| Set the viewport to 320 pixels wide. | The buttons stack and the page fits without sideways scrolling. |

### What has been checked

In desktop Chrome, the file picker accepted the bundled CSV and rejected a
zero-byte replacement. The keyboard sample action, removal and theme persistence
worked. The page fit in 320, 390 and 480 pixel wide test frames. Simulated drops
covered multiple files, long names, plain-text rendering of markup-like names,
invalid types, blank data, file signatures, and the 10 MB boundary. Selection
accepted 10,000,000 bytes and rejected 10,000,001 bytes. These are selection
tests only. Large-file parsing performance has not been measured.

### Known limits

The 10 MB limit is provisional. The file signature is a short pattern at the
start of a file. It can catch some renamed or protected files, but it cannot
prove that an Excel workbook is valid. Header-only files, damaged archive
contents, encodings and sheet contents still need full parsing. Testing with
real workbooks, physical phones, local offline opening, Edge, Firefox and
Safari remains open.

## Remaining plan

- Day 2 — read CSV and Excel, select a sheet and preview up to 100 rows.
- Days 3–4 — add cleaning actions, date choices, undo and reset.
- Day 5 — add safe CSV and XLSX exports.
- Day 6 — check accessibility, errors, browser compatibility and performance.
- Day 7 — finish the README with a verified public demo and screenshot,
  deploy the root folder to GitHub Pages and tag v1.0.0 after testing.

## Contributing

Use made-up data in issue reports. Include the browser, steps, expected
result and actual result. Keep changes focused and repeat the relevant tests.
Do not commit personal spreadsheets. The included .gitignore excludes CSV and
XLSX files by default, with an exception for the bundled sample.

Released under the [MIT License](LICENSE).

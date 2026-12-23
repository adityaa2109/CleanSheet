# CleanSheet walkthrough and release checks

The app runs directly from the project folder. For automated checks use `node --test tests/regression.cjs` from that folder. The following steps are also useful for learning how the pieces fit together. Each day includes a suggested commit message for anyone rebuilding the project in stages.

## Quick clean and sharing

- Open the homepage and toggle **Before** and **After**. The sample preview shows the first six rows of each version. Check for a duplicate, a blank row and extra spaces before cleaning. The result has six rows and seven columns.
- Open [the demo](https://adityaa2109.github.io/CleanSheet/?demo=1). Verify that only the built-in sample loads. Choose **Quick clean** and check the five trimmed cells, one duplicate, one blank row and one empty column. The ambiguous date should stay unchanged.
- Run **Quick clean** again. Check that it reports no changes. Select **Undo** once to get back the original eight rows and eight columns. Download both formats and reopen them.
- Open a file with an invented name and content. Choose **Copy demo link** and check that the clipboard contains only `https://adityaa2109.github.io/CleanSheet/?demo=1`. With clipboard permission denied, the same URL should appear in a selectable field. Check that **Star on GitHub** opens the intended project in a separate tab and leaves the sheet untouched.

## Day 1 — choose a file

Open the page, navigate with Tab and use Enter on **Try sample data**. The name should be `sample-messy.csv`. Switch theme and reload. The file should clear. The theme should remain if browser storage is allowed.

## Day 2 — read and preview

A parser turns file contents into rows and cells. Separating the header row lets CleanSheet keep repeated names without losing columns.

- Open the sample. Expect 8 data rows and 8 columns. The first ID should be 00017. Scroll across to Notes. A quoted comma and a two-line cell should each stay in a single cell.
- Open a CSV with 101 data rows. Expect 101 in the summary and 100 in the scrollable preview. Scroll down to check that the header stays visible.
- Open a workbook with two different sheets. Choose one, make a change and try switching. Cancel to keep your work, then confirm to load the other sheet.

Suggested commit — `Read CSV and XLSX files and preview the selected sheet`

## Day 3 — clean rows and spaces

Reload the sample. Use the individual tools below Quick clean. Exact duplicate checks compare every cell, so trimming first can make more rows match.

- Trim spaces. Expect 5 changed cells. Repeat and expect no changes.
- Remove duplicates. Expect 1 fewer row.
- Remove empty data. Expect 1 empty row and 1 unnamed column removed. Six rows and seven columns remain.

Suggested commit — `Trim spaces and remove duplicate and empty records`

## Day 4 — names, dates and history

Continue from Day 3. Clean column names. Expect seven renamed headers, including `city` and `city_2`. Choose **Format dates** and tick only `join_date`.

- Apply should remain disabled until you choose a date order. Choose day first. Expect 3 dates changed, with invalid values unchanged at current sheet rows 5 and 7.
- Undo twice. Expect the previous date text and column names. Reset restores the input, including all 8 original rows and 8 columns.
- Repeat with month first. Expect 03/04/2026 to become 2026-03-04.

History shares unchanged rows across versions to save memory. Reset keeps a separate reference to the original data.

Suggested commit — `Normalize headers and selected dates with undo and reset`

## Day 5 — download both formats

Download the cleaned sample as CSV and XLSX. Both filenames should start with `sample-messy-cleaned`. Confirm the Excel warning. Reopen both in CleanSheet.

- The CSV should contain an apostrophe before =2+3. Hindi and Marathi should remain readable.
- XLSX should contain one sheet called Cleaned. The first ID should retain its zeros and =2+3 should stay literal text. Open the result in your spreadsheet program to check its behavior separately.

Suggested commit — `Export safe UTF-8 CSV and text-only XLSX copies`

## Day 6 — screen sizes and bad files

Use keyboard navigation in both themes. At 320 pixels wide, scroll the table horizontally without moving the whole page. Repeat on a phone and in Chrome, Firefox, Safari and Edge. Report the device, browser version and actual outcome.

With a valid file loaded, separately try a PDF, two files, a zero-byte CSV, a header-only CSV, a broken XLSX, a password-protected workbook and a file over 10 MB. Each should give guidance and preserve the previous data. On a local copy, temporarily move a parser file out of the vendor folder and reload. Expect recovery instructions. Restore it and reload.

Suggested commit — `Improve responsive controls and add data safety regression tests`

## Day 7 — publish and verify

Run the automated tests. Compare the before-and-after illustration in the README with the sample. Publish from main at the repository root, then verify the deployed version before creating a GitHub release tagged v1.0.0.

Suggested commit — `Document deployment, tested limits and the release checklist`

### Git commands for your own edits

Use `git status` first. Stage only files you intend to share. The command below stages an example change to the cleaning code and its tests on your own branch.

```sh
git status
git add data.js tests/regression.cjs
git diff --cached
git commit -m "Improve cleaning rules and test coverage"
git push -u origin HEAD
```

To get the finished project in a fresh folder, follow the clone instructions in the README. If your local repository has outstanding edits, save them on a separate branch before updating.

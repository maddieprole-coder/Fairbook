# Payroll Check

Drag in the monthly payroll workbook and get an instant **ALL PASS** or **ISSUES FOUND** before you run payroll.
It checks the `Client` and `Summary` tabs cell by cell. Every problem links straight to the cell that needs fixing.

**Your files never leave your computer.** The page runs entirely in your browser. Nothing is uploaded, and passwords are never stored.

## What it checks

| Check | What it catches |
|---|---|
| Intact formulas | A typed number (such as `0` or `15`) over a formula, on employee rows, site total rows and the Summary tab. Broken `#REF!` formulas, including ones that still show an old number, and on unused template rows. Any row whose formula differs from the rest of its column (for example a total that leaves out the redundancy column). |
| Weekly hours & pay | Daily hours that do not add up to the weekly total. Weekly hours × rate that does not equal weekly pay. |
| Monthly totals | End-of-row monthly columns (hours, basic pay, holiday pay, gross) that do not add up from the weeks. |
| Site totals | Total rows that do not equal the sum of their employees (for example, a new starter added below the SUM range). |
| Summary reconciliation | Every Summary figure (weekly hours and pay, holiday pay, memo, monthly totals) must match the Client tab to the penny, per cost centre or per employee. It also flags a cost centre or person missing from the Summary, and "Difference" columns that are not Actual − Budget. |
| Holiday & rate | `H` days with no holiday hours, a rate of £0.00, or holiday hours that do not match the person's normal shift. |
| Clean input data | Missing employee numbers, one number used for two differently spelled names, stray spaces, cells that contain only spaces, hours stored as text, invalid codes, and day headers left over from another period (for example "Tues 31st Apr"). |
| HR review items | `S` or `SSP` for 4+ days in a row (SSP / fit note), `A`, `ML`, `L` (leaver), memo amounts, redundancy pay, and holiday-only staff. These are listed for review and do not fail the check. |

**Holiday dates tab:** lists everyone marked `H` with their exact dates (for example "Mon 20 – Fri 24 Apr"). Tick each person when their holiday form matches. Then add any form you hold that is not on the spreadsheet: that holiday was never entered, so the person would not be paid for it. The count goes into the sign-off record.

Columns are found from the headers (day names or dates, Total Hrs, Pay, Rate, Emp No and so on). There are no hard-coded row numbers, so it works with any number of sites and employees. If a workbook is laid out differently, adjust it in **Settings**. Settings are remembered in your browser.

**Password-protected workbooks** open directly: the page asks for the password and opens the file in your browser.

## Sign-off audit trail

After a clean check, use **Sign off period** to freeze the period's headcount, hours, holiday hours and pay with your name. Each record also stores the file's SHA-256 fingerprint, which changes if anyone edits the workbook afterwards.
Records are kept in **Sign-off history**. They live in this browser, so use **Backup (.json)** regularly and keep the file with the payroll records. **Restore backup** brings them back on another computer.

## Put it on GitHub Pages (one-off, about 5 minutes)

1. Create a new repository on GitHub (for example `payroll-check`) and upload the contents of this folder, or push it with git.
2. In the repository, go to **Settings → Pages** and set **Source** to **GitHub Actions**.
3. The workflow in `.github/workflows/pages.yml` runs the tests and publishes the site. Your link appears under **Settings → Pages** (for example `https://<your-username>.github.io/payroll-check/`).

Bookmark that link. Each month: open it, drag the workbook in, fix anything red, then sign off.

> The repository holds only the app and two made-up demo workbooks. `.gitignore` blocks `.xlsx` files outside `samples/`, so real payroll files are not committed by accident. GitHub Pages needs a public repository on a free GitHub plan. The published site contains no payroll data.

## Run it locally

Open `index.html` directly, or serve the folder:

```bash
python3 -m http.server 8000
```

Then go to http://localhost:8000. Password-protected files need `localhost` or `https`.

## For maintainers

- `checker.js`: all the checking rules (no user interface; also runs in Node).
- `app.js`, `index.html`, `styles.css`: the page.
- `decrypt.js`: opens password-protected `.xlsx` files (Excel 2010+ AES encryption) with the browser's built-in crypto.
- `vendor/xlsx.full.min.js`: SheetJS spreadsheet reader. The deploy workflow swaps in the latest patched build.
- `node tools/test.js`: regression test. The clean sample must pass and every planted error must be caught.
- `node tools/make-samples.js`: rebuilds the demo workbooks (needs LibreOffice for recalculation).

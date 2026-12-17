# Payroll Check

Drag in the monthly payroll workbook and get an instant **ALL PASS** or **ISSUES FOUND** before you run payroll.
It checks the `Client` and `Summary` tabs cell by cell. Every problem links straight to the cell that needs fixing.

**Your files never leave your computer.** The page runs entirely in your browser. Nothing is uploaded, and passwords are never stored.

## Quickest way to use it

Use the website link, or download `payroll-check.html` from this repository (also linked on the page as "download a one-file copy"). It is the whole checker in one file: double-click it, or keep it on your desktop, and drag workbooks onto it. No unzipping or internet needed.

> Do not paste `payroll-check.html` or the other files into GitHub's web editor: it cuts off anything over 1 MB and the page stops working. Upload files with **Add file → Upload files** instead.

## Payroll report page

Open **Payroll report** at the top of the page (or add `#report` to the link) and drop in the summary sheet. It lists each person once, with their pay from all sites and workbooks added together, named (initials + surname) and ordered by employee number like the payroll software's report. **Pay due** should match the report's **Pre-Tax Payment**. SSP and ML days are shown so you know who should have SSP or Parental Payments instead. Tick each line when it matches, or click **Print payroll report** for an A4 landscape page with a tick box per person. Workbooks for a different period are never added in.

## Sickness page

Open **Sickness** at the top of the page (or add `#sick` to the link). Every workbook you check on the Site checker adds its S and SSP days here, so by the end of the period it lists everyone's sickness from all your sheets: one line per person (all their sites and jobs together, each day counted once), with each sickness spell and its calendar days, the number of days sick, the code, and **Sick note needed** when a spell is longer than 5 calendar days (rest days inside a spell count, so someone who works 3 days a week can reach it), otherwise **Self-certify**. It opens on the current (newest) period; earlier periods are buttons at the top. The 5-day limit is `sickNoteDays` in the settings. Tick each person as **Sent** once it has gone to payroll, then **Print** or **Download Excel**. The list is kept in this browser for each period; checking a site's workbook again replaces its earlier copy, and the × on a workbook takes it off the list.

## Combine sheets page

Open **Combine sheets** and drop in all the site payroll workbooks at once (password-protected ones too). Download one workbook with each site's block from its Client tab, one under another: site name, header, everyone on the site and the site total, in the order of the list (use the arrows to change it).

No figure changes. Every cell is copied exactly as it is. Formulas move to their new rows, and each one is worked out again to prove it gives the same figure as before. A formula that might not (a broken `#REF!`, a link to another tab, a figure that does not match its own formula) is left out, and the cell keeps its figure. The page lists every such cell. Columns are matched by their headings, so a workbook with an extra column (such as Total Sickness Days) still lines up.

## Next period page

Open **Next period** (`#next`) and drop in this period's site workbooks, password-protected ones too. Each one comes back ready for the next period, with a new file name (period number + 1, period 13 goes back to 1, and the dates moved on: `Period 10 … 14Nov - 11Dec` becomes `Period 11 … 12Dec - 8Jan`).

- Only the Client tab changes. The day headings move on to the next period's dates (written the same way, e.g. `Sat 12th December`). HOL PAY HOURS and MEMO AMOUNT £ are emptied, and the comments (notes) on the Client tab are removed. A tick box also empties day boxes that hold a letter (H, S, SSP, ML, PL …).
- Everything else stays byte for byte as it was: formatting, formulas, people, rates, hours and the other tabs. The workbook's own files are edited, so nothing is lost by opening and saving it again.
- Formulas that used the emptied cells (holiday pay, totals, the Summary tab's SUMIFs) get their figures worked out again, and Excel is told to work everything out again when the file is opened.
- A workbook with a password gets the same password back (Excel's AES-256 encryption).
- The dates are worked out from the day headings (most headings win, so one odd heading does not matter), or from the file name. The period number and first day can be changed by hand. Download each workbook, or all of them as one .zip.

## Holiday forms

Drop holiday forms (PDF or Word .docx, as many as you like) on the Site checker page, with or without the workbooks. They appear at the top of the **Holiday dates** tab. Each form is matched to its site, then to the person (employee number, or name), then its dates are compared with the **H** days:

- **Matches**: the person is ticked as received automatically.
- **Dates differ** or **form but no H on the sheet**: red error, so the holiday is fixed before payroll.
- **Scanned forms** (a PDF of pictures, one or many pages): every page is its own form. The typed name, employee number and site are read on your computer (website only), so the person is found by itself, including the right row for weekend or night work. Handwritten dates cannot be read reliably, so the dates table is shown next to the H days on the sheet: click **Dates match: tick and sign**, **Dates differ** or **Nothing in this period**.
- **Typed running-log forms** (one row per booking with From | To): only the rows in this period are compared, signature dates are ignored, and only the weekdays the person works count.
- **Photos, or scans in the one-file copy**: choose the person from a list, then confirm the dates the same way.
- Forms for sites in other workbooks wait until that workbook is dropped in.

Word forms keep their look in the PDF (tables, fonts, logo), drawn in your browser. Enter your initials in **Checked by**, then click **Print signed forms · <site>**. You get one PDF per site: a cover sheet listing everyone on holiday, then every checked form with a small light-pink stamp in the top-left margin, like "✓ Checked P10 10/12/26 MP" (the period number comes from the workbook file name). Forms stay in your browser only and are forgotten when the page closes; the ticks are remembered.

## What it checks

| Check | What it catches |
|---|---|
| Intact formulas | A typed number (such as `0` or `15`) over a formula, on employee rows, site total rows and the Summary tab. Broken `#REF!` formulas, including ones that still show an old number, and on unused template rows. Any row whose formula differs from the rest of its column (for example a total that leaves out the redundancy column). |
| Weekly hours & pay | Daily hours that do not add up to the weekly total. Weekly hours × rate that does not equal weekly pay. |
| Monthly totals | End-of-row monthly columns (hours, basic pay, holiday pay, gross) that do not add up from the weeks. |
| Site totals | Total rows that do not equal the sum of their employees (for example, a new starter added below the SUM range). |
| Summary reconciliation | Every Summary figure (weekly hours and pay, holiday pay, memo, monthly totals) must match the Client tab to the penny, per cost centre or per employee. It also flags a cost centre or person missing from the Summary, and "Difference" columns that are not Actual − Budget. |
| Holiday & rate | `H` days with no holiday hours, a rate of £0.00, or holiday hours that do not match the person's normal shift. |
| Clean input data | Missing employee numbers, one number used for two different people or spellings, more than 24 hours in one day for the same person across their sites (working at several sites is fine), the same person twice on one site with the same job title and pay rate (a repeat is fine if either differs), stray spaces in employee numbers and hours (spaces around names are ignored), cells that contain only spaces, hours stored as text, invalid codes, and day headers left over from another period (for example "Tues 31st Apr"). |
| HR review items | `S` or `SSP` for 4+ days in a row (SSP / fit note), `A`, `ML` (maternity), `PL` (paternity), `L` (leaver), memo amounts, redundancy pay, and holiday-only staff. These are listed for review and do not fail the check. |

**Holiday dates tab:** lists everyone marked `H` with their exact dates (for example "Mon 20 – Fri 24 Apr"). Tick each person when their holiday form matches. Then add any form you hold that is not on the spreadsheet: that holiday was never entered, so the person would not be paid for it. The count goes into the sign-off record.

Columns are found from the headers (day names or dates, Total Hrs, Pay, Rate, Emp No and so on). There are no hard-coded row numbers, so it works with any number of sites and employees. If a workbook is laid out differently, adjust it in **Settings**. Settings are remembered in your browser.

**Password-protected workbooks** open directly: the page asks for the password and opens the file in your browser.

## Sign-off audit trail

After a clean check, use **Sign off period** to freeze the period's headcount, hours, holiday hours and pay with your name. Each record also stores the file's SHA-256 fingerprint, which changes if anyone edits the workbook afterwards.
Records are kept in **Sign-off history**. They live in this browser, so use **Backup (.json)** regularly and keep the file with the payroll records. **Restore backup** brings them back on another computer.

## The website (GitHub Pages)

The page is served straight from the `main` branch: **Settings → Pages → Source: Deploy from a branch → `main` / `(root)`**. There is no build step: what is in the repository is what is on the site. Your link appears under **Settings → Pages**.

Bookmark that link. Each month: open it, drag the workbook in, fix anything red, then sign off.

> The repository holds only the app and two made-up demo workbooks. `.gitignore` blocks `.xlsx` files outside `samples/`, so real payroll files are not committed by accident.  The published site contains no payroll data.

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
- `vendor/xlsx.full.min.js`: SheetJS spreadsheet reader. Version 0.18.5.
- `node tools/test.js`: regression test. The clean sample must pass and every planted error must be caught. It runs on GitHub on every push (`.github/workflows/test.yml`).
- `node tools/stamp.js`: run before each push. It adds a version to the script and style links in `index.html`, so browsers load the new copy straight away.
- `node tools/build-single.js`: rebuilds the one-file copy into `dist/`; copy `dist/payroll-check.html` to the top folder after changing the app.
- `node tools/make-samples.js`: rebuilds the demo workbooks (needs LibreOffice for recalculation).

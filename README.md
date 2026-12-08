# Statements

A single web page that turns PDF bank statements into Excel workbooks. It replaces the
Python scripts (`Axos_parse_statement.py`, `chase_parse_statement.py`,
`EverBank_parse_transactions.py`, `EverBank_interest_statement.py`,
`M1_parse_transactions.py`, `M1_interest_statement.py`) and produces the same
workbooks: same columns, colors, number formats, totals and reconciliation warnings.

Everything runs in the browser. Statements are read on the computer that opens the page
and are never uploaded anywhere; only the page itself comes from GitHub.

## Tabs

| Tab | Choose | Get |
|---|---|---|
| Axos Bank | Basic Business Checking statements | `Axos_statement_activity.xlsx` – Date, Description, Credits, Debits. "AUTOPAYBUS CHASE CREDIT" rows are left out. |
| Chase Bank | Southwest Rapid Rewards card statements | `Chase_statement_activity.xlsx` – Date, Description, Amount. Automatic payments are left out. |
| EverBank | Checking statements | `EverBank_statement_activity.xlsx` – Date, Description, Details, Additions, Subtractions, Balance, with totals. Each statement is checked against its "Ending totals" line. |
| EverBank | Savings statements | `EverBank_interest_summary.xlsx` – statement date and interest earned, with a total. |
| M1 Finance | Savings statements (once, for both) | `M1_statement_activity.xlsx` – transactions with a running balance, checked against the Summary section; `M1_interest_summary.xlsx` – interest applications with a total. |

Pick or drop the PDFs, click the process button, then **Download**. Files are processed in
name order, like the scripts. Below the button the page shows the same messages the
scripts printed (transaction counts, skipped files, and any `WARNING` where the totals
don't match the statement) and a preview of the rows.

### EverBank account holder name

The checking statement prints the account holder's name between transactions; the
script skipped those lines so they weren't taken as transaction details. The page reads
the name from each statement (the text before the date on the line above
"Days in stmt period:"), so nothing needs to be entered and no name is stored here.

## Hosting on GitHub Pages

Settings → Pages → Source: **Deploy from a branch**, branch `main`, folder `/ (root)`.
The page will be at `https://<user>.github.io/<repository>/`.

GitHub Pages for a private repository needs a paid GitHub plan (Pro or higher); on a free
plan, run the page locally (below) or make the repository public. A Pages site is
public even when the repository is private. That is fine here because the page holds no
data and statements never leave the computer.

## Installing as an app

In Chrome or Edge, use the install icon at the right of the address bar (or the browser
menu → Install). The app opens in its own window with the bank icon. If it was installed
before the icon was added, uninstall it and install it again to pick up the new icon.

## Running locally

The page must be served over http (browsers block module scripts from `file://`):

```
python -m http.server 8000
```

then open http://localhost:8000.

## Files

```
index.html             the page
css/style.css          styling
js/app.js              tabs, file pickers, results and downloads
js/config.js           which tabs and buttons exist
js/banks/axos.js       port of Axos_parse_statement.py
js/banks/chase.js      port of chase_parse_statement.py
js/banks/everbank.js   ports of EverBank_parse_transactions.py and EverBank_interest_statement.py
js/banks/m1.js         ports of M1_parse_transactions.py and M1_interest_statement.py
js/banks/common.js     shared date helpers and the two shared workbook layouts
js/pdf-text.js         PDF text extraction shaped like pdfplumber (words, lines, dedupe_chars)
js/xlsx-writer.js      small .xlsx writer (styles, widths, frozen header, filter, formulas)
manifest.webmanifest   app name and icons for installing the page as an app
icons/, favicon.ico    bank icon (icons/icon.svg is the source; the PNGs are made from it)
tests/run-node.mjs     runs any processor from the command line (for testing)
vendor/                pdf.js (Mozilla) and fflate, bundled so the page doesn't depend on other sites
```

## Testing from the command line

With Node.js 20 or later:

```
node manifest.webmanifest   app name and icons for installing the page as an app
icons/, favicon.ico    bank icon (icons/icon.svg is the source; the PNGs are made from it)
tests/run-node.mjs everbank-checking path/to/pdfs out.xlsx "Jane Q Public"
```

Processor ids: `axos`, `chase`, `everbank-checking`, `everbank-interest`,
`m1-transactions`, `m1-interest`.

## Privacy

Don't commit statements or the workbooks made from them. `.gitignore` blocks PDF and
Excel files.

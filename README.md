# Hamilton Payroll

A browser-based payroll reconciliation and draft invoice tool for Hamilton. Upload the calculated Hamilton Payroll Working workbook and the Gusto Payroll Journal PDF, then select the worksheet for the report's pay date. The tool reconciles workbook check amounts and allocations to Gusto totals and generates a draft invoice CSV by property.

Optionally upload one or more Gusto contractor payment receipts. Enter a property code for each receipt and add a memo if needed. Each receipt creates a separate draft using GL 67525. Missing property codes and suspected duplicate receipts block CSV export. You can also upload the ResMan InvoicePrint PDF to compare the property totals and upload journal entry PDFs for date and balance reference.

## Mapping

| Description | GL |
| --- | --- |
| Maintenance wages | 67430 |
| Leasing or manager wages | 67400 |
| Payroll tax from workbook allocations | 67465 |
| Contractor payment | 67525 |
| Accounts payable credit | 20000 |

The October 30 workbook splits the payroll invoice into $6,058.21 for CON and $4,689.47 for PFA. Those two amounts match the $10,747.68 employer cost on the Gusto report. The contractor payment is an additional $1,512.40 for PFA. Dates, pay amounts and property totals are read from each run's source files. The invoice vendor defaults to JMB Management LLC and can be changed.

The app uses the saved formula results and the employee allocation columns in the Hamilton workbook. Open and save the workbook in Excel after updating each new pay period. The VBA macro itself was unavailable for validation. This app does not populate the macro's Main Data, reconstruct allocation rules from raw Gusto files, or create journal entries. Bonuses, unrecognized roles, fractional-cent allocations and mismatches are surfaced for review before export. The CSV is a review file and uses generated draft references. It has not been validated as a direct ResMan import format.

## Deploy on Vercel from GitHub

1. Extract the ZIP and commit the extracted files to GitHub with `package.json` and `vercel.json` in the repository root.
2. Import the repository in Vercel. Use the folder containing `vercel.json` as the root directory.
3. Deploy using the included settings. The Vite project uses Node.js 22, `npm ci`, `npm run build`, and the `dist` output directory.

For local development run `npm ci`, `npm test`, and `npm run dev`. There is no required API key, portal login, or database. The ZIP contains source code and synthetic tests only. Payroll documents are processed in memory in the browser.

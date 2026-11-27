# Hamilton Payroll

Upload the calculated Hamilton Payroll Working workbook and the Gusto Payroll Journal PDF. Choose the worksheet for the report's pay date. The tool reconciles the workbook checks and allocations to Gusto and prepares separate ResMan template-shaped Excel workbooks.

| Output | Property or account | Source |
| --- | --- | --- |
| Journal entry | JMB 0801 (JMBGroup) | Gusto net pay and employer cost less net pay |
| Payroll bills | PFA and CON | Reconciled property allocations and expense GLs from the workbook |
| Optional contractor bills | PFA or CON | Each uploaded contractor receipt and its selected property |

For the JMB journal choose **Cash** or **Accrual** and enter the accounting book if required by your ResMan setup. Debit GL 67000 for wages and GL 67465 for payroll taxes. Credit bank GL 10081 separately for net pay and payroll taxes. The journal template has no property column. Use the JMBGroup property context in ResMan.

For invoices, the vendor defaults to JMB Management LLC. The invoice, accounting and due dates use the pay date. Invoice amounts are shown as positive bills with maintenance GL 67430, leasing or manager GL 67400, and payroll tax GL 67465. Optional contractor bills use GL 67525 and require a property code for each receipt. The invoice template has no credit GL column.

You can supply an optional InvoicePrint PDF to compare property totals and journal PDFs for reference. Unrecognized property mappings, duplicate contractor receipts and other invoice issues block the invoice files. An employee reconciliation issue blocks both output types. An invoice-only issue does not block a balanced payroll journal. Review the files in ResMan before posting. This tool does not connect to or post in ResMan.

The app reads the saved formula results in the workbook. Recalculate and save it in Excel after updating the payroll period. Bonuses, unrecognized roles, fractional-cent allocations and mismatches are surfaced for review before export.

## Deploy on Vercel from GitHub

1. Extract the ZIP and commit the extracted files to GitHub with `package.json` and `vercel.json` in the repository root.
2. Import the repository in Vercel. Use the folder containing `vercel.json` as the root directory.
3. Deploy using the included settings. The Vite project uses Node.js 22, `npm ci`, `npm run build`, and the `dist` output directory.

For local development run `npm ci`, `npm test`, and `npm run dev`. There is no required API key, portal login, or database. The ZIP contains source code and synthetic tests only. Payroll documents are processed in memory in the browser.

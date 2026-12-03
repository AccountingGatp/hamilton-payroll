# Hamilton Payroll

Upload one Gusto Payroll Summary PDF, plus multiple contractor payment PDFs and receipts when available. Select the payroll period read from the Gusto report, then confirm the vendor, accounting date, employee property splits and expense accounts. Allocations can be remembered in the current browser at the user's option. Payroll source documents are processed in the browser.

The Working Sheet applies the validated check less bonus, share of regular pay, employee plus employer tax, and property allocation formulas. Supported allocations are 100% CON, 100% PFA and a 50/50 split. The report must tie from employee pay and tax lines to the printed payroll totals. Bonus/commission, materially different report layouts, unsupported deductions and fractional-cent splits require review.

Contractor Files and Payment Receipts accept the previously supplied Gusto contractor payment PDF layout. The app matches payee, payment date and amount across the two input groups. A match produces one contractor draft. Confirm the property before downloading invoices.

The Downloads section provides the Working Sheet, the JMB 0801 Accrual General Entry, and separate PFA and CON ResMan invoice files when applicable. The invoice and due dates use the Gusto payday. The selected accounting date applies to the journal date and invoice accounting date. The journal uses JMBGroup in ResMan, as its template has no property column. The app does not connect to or post in ResMan.

## Deploy on Vercel from GitHub

1. Extract the ZIP and commit the extracted files to GitHub with `package.json` and `vercel.json` in the repository root.
2. Import the repository in Vercel. Use the folder containing `vercel.json` as the root directory.
3. Deploy using the included settings. The Vite project uses Node.js 22, `npm ci`, `npm run build`, and the `dist` output directory.

For local development run `npm ci`, `npm test`, and `npm run dev`. There is no required API key, portal login, or database. The ZIP contains source code and synthetic tests only. Payroll documents are processed in memory in the browser.

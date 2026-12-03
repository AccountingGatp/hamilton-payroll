export const invoiceHeaders = [
  'Invoice Number', 'Bill or Credit', 'Invoice Date', 'Accounting Date', 'Vendor',
  'Invoice Description', 'Line Item Number', 'Property Abbreviation', 'Location',
  'GL Account', 'Line Item Description', 'Amount', 'Expense Type', 'Is Replacement Reserve',
  'Payment Date', 'Reference Number', 'Payment Method', 'Department', 'Due Date',
  'Quantity', 'Unit Price', 'Tax', 'Received Date', 'Document Url'
]

export const journalHeaders = [
  'Date', 'GL Account Number', 'Description', 'Debit (Enter as positive)',
  'Credit (Enter as positive)', 'Accounting Basis', 'Accounting Book', 'Department'
]

export const invoiceProperties = ['PFA', 'CON']

const fromCents = amount => amount / 100
const asDate = payDate => new Date(payDate + 'T00:00:00Z')

export function journalSheet(gusto, basis, book) {
  if (!['Cash', 'Accrual'].includes(basis)) throw new Error('Choose Cash or Accrual for the JMB 0801 journal entry.')
  const taxes = gusto.employerCost - gusto.net
  if (!Number.isSafeInteger(gusto.net) || !Number.isSafeInteger(taxes) || gusto.net <= 0 || taxes < 0) {
    throw new Error('Payroll amounts cannot be represented by the JMB journal template.')
  }
  const date = asDate(gusto.postingDate || gusto.payDate)
  const lines = [
    ['10081', 'Net Pay', null, gusto.net],
    ['10081', 'Payroll Taxes Pay', null, taxes],
    ['67000', 'Wages', gusto.net, null],
    ['67465', 'Payroll Taxes', taxes, null]
  ]
  return {
    filename: 'ResMan-JMB-0801-JE-' + gusto.payDate + '.xlsx', name: 'Data',
    headers: journalHeaders, dateColumns: [1], moneyColumns: [4, 5],
    rows: lines.filter(([, , debit, credit]) => debit || credit).map(([gl, description, debit, credit]) =>
      [date, gl, description, debit === null ? null : fromCents(debit),
        credit === null ? null : fromCents(credit), basis, book.trim() || null, null])
  }
}

export function invoiceSheets(drafts, gusto, vendor, payrollDescription) {
  const date = asDate(gusto.payDate)
  const postingDate = asDate(gusto.postingDate || gusto.payDate)
  const [year, month, day] = gusto.payDate.split('-')
  const numberDate = [month, day, year].join('.')
  return invoiceProperties.map(property => {
    let contractorNumber = 0
    const rows = drafts.filter(draft => draft.property === property).flatMap(draft => {
      const contractor = draft.type === 'Contractor payment'
      const number = contractor ? numberDate + '_' + property + '_Contractor_' + (++contractorNumber)
        : numberDate + (property === 'PFA' ? ' ' : '_') + property
      const description = contractor ? 'Contractor payment · ' + draft.lines[0].memo : payrollDescription
      return draft.lines.map((line, index) =>
        [number, 'Bill', date, postingDate, vendor, description, index + 1, property, null, line.account,
          line.memo, fromCents(line.amount), 'General', 'False', null, null, null, null, date,
          1, fromCents(line.amount), null, null, null])
    })
    return {
      filename: 'ResMan-' + property + '-Invoices-' + gusto.payDate + '.xlsx', name: 'Sheet 1',
      headers: invoiceHeaders, dateColumns: [3, 4, 15, 19, 23], moneyColumns: [12, 21, 22], rows
    }
  }).filter(sheet => sheet.rows.length)
}

export async function spreadsheetFile(sheet) {
  const {default: ExcelJS} = await import('exceljs/dist/exceljs.min.js')
  const workbook = new ExcelJS.Workbook()
  for (const part of [sheet,...(sheet.additionalSheets ?? [])]) {
    const tab = workbook.addWorksheet(part.name)
    tab.addRows(part.preamble ?? [])
    tab.addRow(part.headers)
    tab.addRows(part.rows)
    for (const col of part.dateColumns) tab.getColumn(col).numFmt = 'mm/dd/yyyy'
    for (const col of part.moneyColumns) tab.getColumn(col).numFmt = '0.00'
    tab.getRow(part.headingRow ?? 1).font = {bold: true}
    for (let index = 0; index < part.headers.length; index++) {
      tab.getColumn(index + 1).width = Math.max(14, part.headers[index].length + 2)
    }
  }
  return workbook.xlsx.writeBuffer()
}

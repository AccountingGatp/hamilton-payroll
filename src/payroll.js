const clean = value => String(value ?? '').replace(/\s+/g, ' ').trim()
const datePattern = /\b(\d{1,2})[/.\-](\d{1,2})[/.\-](\d{2}|\d{4})\b/
const dollars = /^-?\$?[\d,]+\.\d{2}$/
export const format = cents => (cents / 100).toLocaleString('en-US', {style:'currency',currency:'USD'})
export function dateKey(value) {
  const input = clean(value)
  const part = input.match(datePattern)
  if (part) {
    const [,m,d,y] = part
    const year = y.length === 2 ? '20' + y : y
    const candidate = new Date(Date.UTC(Number(year), Number(m)-1, Number(d)))
    return candidate.getUTCMonth() === Number(m)-1 && candidate.getUTCDate() === Number(d)
      ? candidate.toISOString().slice(0,10) : ''
  }
  if (/^[a-z]{3,9} \d{1,2},? \d{4}$/i.test(input)) {
    const date = new Date(input + ' UTC')
    if (!Number.isNaN(date.valueOf())) return date.toISOString().slice(0,10)
  }
  return ''
}

export const cents = value => Math.sign(value) * Math.round(Math.abs(value) * 100 + 1e-8)
export const sum = (lines, key = 'amount') => lines.reduce((total, line) => total + line[key], 0)
const normalized = value => clean(value).toLowerCase()

function numeric(sheet, row, col) {
  const cell = sheet.getCell(row, col)
  let value = cell.value
  if (value && typeof value === 'object' && 'formula' in cell) {
    if (cell.formula) {
      value = cell.result
      if (typeof value !== 'number' || !Number.isFinite(value)) {
        throw new Error(sheet.name + ' cell ' + cell.address + ' has no calculated value. Recalculate and save the workbook in Excel.')
      }
    }
  }
  if (value === null || !clean(value)) return 0
  if (typeof value !== 'number' || !Number.isFinite(value)) throw new Error(sheet.name + ' cell ' + cell.address + ' must be numeric.')
  return value
}

function headingText(cell) {
  const value = cell.value
  if (value && typeof value === 'object') {
    if (Array.isArray(value.richText)) return clean(value.richText.map(part => part.text ?? '').join(''))
    return clean(value.text ?? value.result)
  }
  return clean(value)
}

export function workingHeader(sheet) {
  return Array.from({length: Math.min(sheet.rowCount, 50)}, (_, i) => i + 1)
    .find(row => row >= 3 && /^regular\b.*\bcheck (?:amt|amount)\b/i.test(headingText(sheet.getCell(row,3)))
      && /payroll tax/i.test(headingText(sheet.getCell(row,7))))
}

function allocationColumns(sheet, header) {
  const columns = []
  for (let col = 8; col < sheet.columnCount; col++) {
    const value = normalized(sheet.getCell(header, col).text)
    const tax = normalized(sheet.getCell(header, col + 1).text)
    if (!/payroll exp/.test(value) || !tax.includes('payroll tax')) continue
    const property = clean(sheet.getCell(header - 2, col).text)
    if (property) columns.push({property, col})
  }
  return columns
}

export function readWorking(sheet) {
  const candidates = Array.from({length: Math.min(sheet.rowCount, 50)}, (_, i) => i + 1)
  const header = workingHeader(sheet)
  if (!header) throw new Error('Choose a pay-period tab with the Hamilton employee allocation columns.')
  const pay = candidates.slice(0,header).map(row => sheet.getCell(row,1).text).find(value => /pay day\s*:/i.test(value))
  const payDate = dateKey(pay?.split(/pay day\s*:/i)[1])
  if (!payDate) throw new Error('Could not read the pay date from the selected tab.')
  const columns = allocationColumns(sheet, header)
  if (!columns.length) throw new Error('Could not find property payroll and tax column pairs.')
  let footer = header + 1
  while (footer <= sheet.rowCount && clean(sheet.getCell(footer,2).text)) footer++
  if (footer === header + 1 || !sheet.getCell(footer,5).formula) {
    throw new Error('Could not identify the employee subtotal immediately below the allocation rows.')
  }
  const lines = []
  const issues = []
  const add = (property, account, memo, value, source) => {
    if (value) lines.push({property, account, memo, value, amount:cents(value), source})
  }
  for (let row = header+1; row < footer; row++) {
    const employee = clean(sheet.getCell(row,2).text)
    const role = clean(sheet.getCell(row,1).text)
    const check = numeric(sheet,row,3)
    const bonus = numeric(sheet,row,4)
    let wages = 0
    let tax = 0
    for (const {property,col} of columns) {
      const work = numeric(sheet,row,col)
      const taxValue = numeric(sheet,row,col+1)
      wages += work
      tax += taxValue
      const account = /maint/i.test(role) ? '67430' : /leas|manager/i.test(role) ? '67400' : ''
      if (work && !account) issues.push(employee + ' has wages and an unmapped role on row ' + row + '.')
      add(property,account,employee,work,'Workbook row ' + row)
      add(property,'67465','Payroll taxes',taxValue,'Workbook row ' + row)
    }
    if (Math.abs(wages-check) > 0.005) issues.push(employee + ' payroll allocation differs from the check amount on row ' + row + '.')
    const expectedTax = numeric(sheet,row,7)
    if (Math.abs(tax-expectedTax) > 0.005) issues.push(employee + ' tax allocation differs from the workbook tax on row ' + row + '.')
    if (bonus) issues.push(employee + ' has a bonus or commission. Review the separate allocation before exporting.')
  }
  const checkTotal = cents(numeric(sheet,footer,3))
  const totalTax = cents(numeric(sheet,footer,7))
  const rawTotal = cents(lines.reduce((value,line)=>value+line.value,0))
  if (rawTotal !== checkTotal + totalTax) issues.push('Workbook allocations do not tie to the check and payroll tax subtotals.')
  const rounding = checkTotal + totalTax - sum(lines)
  if (rounding && rawTotal === checkTotal + totalTax) {
    issues.push('The workbook has fractional-cent allocations. Round the affected amounts to cents and reconcile the property totals before exporting.')
  }
  const combined = new Map()
  for (const line of lines) {
    if (line.account === '67465' && combined.has(line.property)) combined.get(line.property).amount += line.amount
    else if (line.account === '67465') combined.set(line.property, {...line, source:'Workbook tax allocations'})
  }
  const output = [...lines.filter(line=>line.account!=='67465'),...combined.values()]
  if (output.some(line => line.amount < 0)) issues.push('Negative allocations require review before creating invoice lines.')
  if (output.some(line => /\//.test(line.property))) issues.push('An active combined property heading requires a specific property code before export.')
  return {payDate,checkTotal,totalTax,lines:output,issues}
}

const amountFrom = values => {
  const match = values.filter(value=>dollars.test(value)).at(-1)
  return match === undefined ? null : cents(Number(match.replace(/[$,]/g,'')))
}

function groupLines(items) {
  const rows = []
  const sorted = items.filter(i=>i.str?.trim()).sort((a,b)=>b.transform[5]-a.transform[5])
  for (const item of sorted) {
    const [,,,,x,y] = item.transform
    if (!rows.length || rows.at(-1).y-y > 2) rows.push({y,cells:[]})
    rows.at(-1).cells.push({x,text:clean(item.str)})
  }
  return rows.map(row=>row.cells.sort((a,b)=>a.x-b.x).map(cell=>cell.text))
}

export async function readDocument(document) {
  const pages = []
  for (let i=1;i<=document.numPages;i++) {
    const page = await document.getPage(i)
    pages.push(groupLines((await page.getTextContent()).items))
    page.cleanup()
  }
  return pages
}

export function readGusto(pages) {
  const rows = pages.flat()
  const title = rows.find(row=>/^payroll journal(?: report)?$/i.test(row.join(' ')))
  const payDays = new Set(rows.flatMap(row=>row.join(' ').split(/pay day\s*:/i).slice(1)).map(dateKey).filter(Boolean))
  const totals = rows.filter(row=>row.includes('Payroll Totals'))
  if (!title || totals.length!==1 || payDays.size!==1) {
    throw new Error('Use a Gusto Payroll Journal PDF containing one pay date and one Payroll Totals section.')
  }
  const index = rows.indexOf(totals[0])
  const block = rows.slice(index,index+12)
  const net = amountFrom(totals[0].slice(totals[0].indexOf('Net Pay')+1))
  const employer = block.findIndex(row=>row.includes('Employer') || row.includes('Employer Cost'))
  const end = block.findIndex((row,i)=>i>employer && row.includes('Cost'))
  const costs = employer<0 ? [] : block.slice(employer,end<0 ? employer+1 : end+1)
  const employerCost = costs.map(amountFrom).find(value=>value!==null) ?? null
  if (net===null || employerCost===null || !totals[0].includes('Net Pay')) throw new Error('Could not read net pay and employer cost from Gusto.')
  return {payDate:[...payDays][0],net,employerCost}
}

export function readContractor(pages) {
  const rows = pages.flat()
  const total = rows.filter(row=>row.includes('Total Payment'))
  const dateRow = rows.find(row=>row.some(value=>/^Date:\s*/i.test(value)))
  const dateIndex = dateRow?.findIndex(value=>/^Date:\s*/i.test(value))
  const date = dateKey(dateRow?.slice(dateIndex).join(' ').replace(/^Date:\s*/i,''))
  const payee = rows.some(row=>row.includes('Paid to')) && dateIndex>0 ? dateRow[dateIndex-1] : ''
  const amount = total.length===1 ? amountFrom(total[0].slice(total[0].indexOf('Total Payment')+1)) : null
  if (!date || amount===null || amount<=0) throw new Error('Could not read one payment date and positive total from the contractor payment PDF.')
  return {date,amount,payee}
}

export function readInvoicePrint(pages) {
  return pages.map((rows,i)=>{
    const dateText = rows.flat().find(cell=>/^Invoice Date:/i.test(cell))
    const property = rows.find(row=>row.length>=4 && /^\d{5}$/.test(row[1]) && /^\d{5}$/.test(row[2]))?.[0]
    const number = rows.flat().find(cell=>/^Invoice Number:/i.test(cell))?.replace(/^Invoice Number:\s*/i,'')
    const amount = amountFrom(rows.find(row=>row.includes('Total:')) ?? [])
    if (!dateText || !property || !number || amount===null) throw new Error('Could not extract InvoicePrint page '+(i+1)+'.')
    return {date:dateKey(dateText),property,number,amount,page:i+1}
  })
}

export function readJournal(pages) {
  const rows = pages.flat()
  const date = dateKey(rows.flat().find(cell=>/Accounting basis.*Date/i.test(cell)))
  const last = rows.findLast(row=>row.length===2 && row.every(value=>dollars.test(value)))
  if (!date || !last) throw new Error('Could not read the journal-entry date and debit and credit totals.')
  return {date,debit:amountFrom([last[0]]),credit:amountFrom([last[1]])}
}

export function reconcile(working, gusto, contractors, prints, options) {
  const issues = [...working.issues]
  if (working.payDate !== gusto.payDate) issues.push('The workbook and Gusto pay dates differ.')
  if (working.checkTotal !== gusto.net) issues.push('The workbook check subtotal differs from Gusto net pay.')
  if (sum(working.lines) !== gusto.employerCost) issues.push('The allocation total differs from Gusto employer cost.')
  const groups = new Map()
  for (const line of working.lines) {
    if (!groups.has(line.property)) groups.set(line.property, {type:'Employee payroll',property:line.property,lines:[]})
    groups.get(line.property).lines.push(line)
  }
  const drafts = [...groups.values()]
  const seenReceipts = new Set()
  for (const contractor of contractors) {
    const property = clean(contractor.property).toUpperCase()
    const memo = clean(contractor.memo) || contractor.payee
    const label = contractor.payee || contractor.file || 'Contractor payment'
    const receipt = JSON.stringify([contractor.date, normalized(contractor.payee || contractor.file), contractor.amount])
    if (seenReceipts.has(receipt)) {
      issues.push('Possible duplicate contractor receipt for ' + label + '. Remove the duplicate or review the source documents.')
      continue
    }
    seenReceipts.add(receipt)
    if (contractor.date !== gusto.payDate) issues.push(label + ' has a payment date different from the payroll pay date.')
    if (!property) issues.push('Enter the property code for ' + label + '.')
    if (!memo) issues.push('Enter the payee or memo for ' + label + '.')
    drafts.push({type:'Contractor payment',property,lines:[
      {property,account:'67525',memo:memo || label,amount:contractor.amount,source:contractor.file || 'Contractor payment PDF'}
    ]})
  }
  if (!drafts.length) issues.push('No payroll draft lines to export.')
  if (!clean(options.vendor)) issues.push('Enter the invoice vendor.')
  const available = new Set(prints)
  const checks = drafts.map(draft=>{
    const total = sum(draft.lines)
    const matches = [...available].filter(ref=>ref.date===gusto.payDate && normalized(ref.property)===normalized(draft.property) && ref.amount===total)
    if (matches.length===1) available.delete(matches[0])
    if (prints.length && matches.length!==1) issues.push(draft.type + ' for ' + draft.property + ' has ' + matches.length + ' matching InvoicePrint pages.')
    return {...draft,total,reference:matches.length===1 ? 'Matches page '+matches[0].page : '—'}
  })
  if (available.size) issues.push(available.size + ' InvoicePrint page(s) did not match any draft.')
  return {drafts:checks,issues}
}

export function draftRows(drafts, payDate, vendor) {
  let contractorNumber = 0
  return drafts.flatMap(({property,type,lines}) => {
    const suffix = type === 'Contractor payment' ? 'Contractor-' + (++contractorNumber) : 'Payroll'
    const reference = [payDate, property, suffix].join('-')
    return lines.map(line => [
      payDate,vendor,property,reference,type,line.account,'20000',line.memo,(line.amount/100).toFixed(2),line.source
    ])
  })
}

import assert from 'node:assert/strict'
import {test} from 'node:test'
import ExcelJS from 'exceljs'
import {readWorking, readGusto, readContractor, readJournal, reconcile, sum, draftRows} from '../src/payroll.js'
import {visibleWorksheets} from '../src/files.js'

function schedule() {
  const sheet = new ExcelJS.Workbook().addWorksheet('May 2031')
  sheet.getCell('A2').value = 'Regular Pay period: 05/03/2031 - 05/16/2031 Pay day: 05/18/2031'
  sheet.getCell('H4').value = 'EAST'
  sheet.getCell('J4').value = 'WEST'
  sheet.getRow(6).values = ['', '', 'Regular (Check Amt)', 'Bonus', 'Salary', 'Ratio', 'Payroll Tax',
    '100% payroll expense','100% payroll tax','100% payroll expense','100% payroll tax']
  sheet.getRow(7).values = ['Maintenance','Employee A',200,0,200,100,50,150,37.50,50,12.50]
  sheet.getCell('C8').value = {formula:'SUM(C7:C7)',result:200}
  sheet.getCell('E8').value = {formula:'SUM(E7:E7)',result:200}
  sheet.getCell('G8').value = {formula:'SUM(G7:G7)',result:50}
  return sheet
}

test('ties property drafts to Gusto and a separate contractor invoice for a new date',()=>{
  const working = readWorking(schedule())
  const gusto = readGusto([[['Payroll Journal Report'],['Regular Pay period: 05/03/2031 - 05/16/2031 Pay day: 05/18/2031'],
    ['Payroll Totals','Regular','Net Pay','$200.00'],['Employer'],['Gross','$250.00'],['Cost']]])
  const contractor = readContractor([[['Paid to'],['Contractor','Date:','May 18, 2031'],['Total Payment','$55.50']]])
  const prints = [
    {date:gusto.payDate,amount:18750,property:'EAST',page:1},
    {date:gusto.payDate,amount:6250,property:'WEST',page:2},
    {date:gusto.payDate,amount:5550,property:'WEST',page:3}
  ]
  const result = reconcile(working,gusto,[{...contractor,property:'WEST'}],prints,{vendor:'Management'})
  assert.deepEqual(result.issues,[])
  assert.deepEqual(result.drafts.map(x=>sum(x.lines)),[18750,6250,5550])
  assert.equal(result.drafts[2].lines[0].memo,'Contractor')
})

test('flags mismatched periods and group totals',()=>{
  const working = readWorking(schedule())
  const gusto = {payDate:'2031-05-19',net:20000,employerCost:25200}
  const result = reconcile(working,gusto,[],[],{vendor:'Management'})
  assert.equal(result.issues.length,2)
  assert.match(result.issues[0],/pay dates differ/)
  assert.match(result.issues[1],/employer cost/)
})

test('detects missing worksheet formula caches and a fractional cent',()=>{
  const sheet = schedule()
  sheet.getCell('H7').value = {formula:'1+1'}
  assert.throws(()=>readWorking(sheet),/no calculated value/)
  sheet.getCell('H7').value = 149.995
  sheet.getCell('J7').value = 50.005
  assert.ok(readWorking(sheet).issues.some(issue=>issue.includes('fractional-cent')))
})

test('reads a separately dated journal with matching debit and credit',()=>{
  const journal = readJournal([[['Accounting basis - Both, Date - 10/6/2026'],['7,852.14','7,852.14']]])
  assert.deepEqual(journal,{date:'2026-10-06',debit:785214,credit:785214})
})

test('lists visible workbook tabs even when a newer payroll layout is not recognized', () => {
  const older = schedule()
  const book = older.workbook
  const newer = book.addWorksheet('Nov 27')
  newer.getCell('A1').value = 'Pay period'
  book.addWorksheet('Hidden', {state: 'hidden'})

  assert.deepEqual(visibleWorksheets(book).map(({sheet, isPayroll}) => [sheet.name, isPayroll]),
    [['Nov 27', false], ['May 2031', true]])
  assert.throws(() => readWorking(newer), /Hamilton employee allocation columns/)
})

test('accepts expanded check amount headings and line breaks', () => {
  const sheet = schedule()
  sheet.getCell('C6').value = ' Regular\n(Check Amount) '
  sheet.getCell('G6').value = 'Payroll\nTax'
  assert.equal(readWorking(sheet).payDate, '2031-05-18')
})

test('a blank merged cell in a historical sheet does not break workbook tab discovery', () => {
  const payroll = schedule()
  const book = payroll.workbook
  const history = book.addWorksheet('Historical')
  history.mergeCells('B4:C4')
  assert.equal(history.getCell('C4').value, null)
  assert.deepEqual(visibleWorksheets(book).map(({sheet, isPayroll}) => [sheet.name, isPayroll]),
    [['Historical', false], ['May 2031', true]])
})

test('reads Gusto journal totals when paid holidays and time off precede gross pay', () => {
  const journal = readGusto([[['Payroll journal'],['Regular','Pay period: 11/09/2031 - 11/22/2031','Pay day: 11/27/2031'],
    ['Payroll Totals','Regular','Net Pay','$200.00'],['Tax','Security'],['Check'],['Overtime','$200.00'],['Amount'],
    ['Paid','Employer'],['40.00','$21.37','Total','$46.00','$246.00'],['Holidays','Cost'],
    ['Time Off','4.00','$80.00'],['Gross','--','$200.00']]])
  assert.deepEqual(journal,{payDate:'2031-11-27',net:20000,employerCost:24600})
})

test('keeps two receipts for the same property separate and requires a code for each', () => {
  const working = readWorking(schedule())
  const gusto = {payDate:working.payDate,net:20000,employerCost:25000}
  const a = {date:gusto.payDate,payee:'Contractor A',amount:1000,property:'WEST'}
  const b = {date:gusto.payDate,payee:'Contractor B',amount:1000,property:'WEST'}
  const options = {vendor:'Management'}
  const result = reconcile(working,gusto,[a,b],[],options)
  assert.deepEqual(result.issues,[])
  const rows = draftRows(result.drafts,gusto.payDate,options.vendor)
  assert.notEqual(rows.at(-2)[3],rows.at(-1)[3])
  assert.match(reconcile(working,gusto,[a,{...b,property:''}],[],options).issues[0],/property code for Contractor B/)
  assert.match(reconcile(working,gusto,[a,a],[],options).issues[0],/duplicate contractor receipt/)
})

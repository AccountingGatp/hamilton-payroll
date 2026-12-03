import assert from 'node:assert/strict'
import {test} from 'node:test'
import ExcelJS from 'exceljs'
import {readWorking, readGusto, readContractor, readJournal, reconcile, sum} from '../src/payroll.js'
import {visibleWorksheets} from '../src/files.js'
import {invoiceSheets, journalSheet, spreadsheetFile} from '../src/resman.js'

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
  const a = {date:gusto.payDate,payee:'Contractor A',amount:1000,property:'PFA'}
  const b = {date:gusto.payDate,payee:'Contractor B',amount:1000,property:'PFA'}
  const options = {vendor:'Management'}
  const result = reconcile(working,gusto,[a,b],[],options)
  assert.deepEqual(result.issues,[])
  const [invoice] = invoiceSheets(result.drafts,gusto,options.vendor,working.description)
  assert.notEqual(invoice.rows.at(-2)[0],invoice.rows.at(-1)[0])
  assert.match(reconcile(working,gusto,[a,{...b,property:''}],[],options).issues[0],/property code for Contractor B/)
  assert.match(reconcile(working,gusto,[a,a],[],options).issues[0],/duplicate contractor receipt/)
})

test('generates a dated, balanced JMB journal in the ResMan journal layout', async () => {
  const gusto = {payDate:'2031-05-18',net:755687,employerCost:907910}
  assert.throws(() => journalSheet(gusto,'Both',''), /Cash or Accrual/)
  const sheet = journalSheet(gusto,'Accrual','Operating')
  const exported = new ExcelJS.Workbook()
  await exported.xlsx.load(await spreadsheetFile(sheet))
  const data = exported.getWorksheet('Data')
  assert.deepEqual(data.getRow(1).values.slice(1), sheet.headers)
  assert.deepEqual(sheet.rows.map(row=>row.slice(1)), [
    ['10081','Net Pay',null,7556.87,'Accrual','Operating',null],
    ['10081','Payroll Taxes Pay',null,1522.23,'Accrual','Operating',null],
    ['67000','Wages',7556.87,null,'Accrual','Operating',null],
    ['67465','Payroll Taxes',1522.23,null,'Accrual','Operating',null]
  ])
  assert.equal(data.getCell('A2').value.toISOString().slice(0,10),gusto.payDate)
})

test('exports separate PFA and CON bill sheets with template dates, quantities and line numbers', async () => {
  const drafts = ['PFA','CON'].map(property=>({property,type:'Employee payroll',lines:[
    {account:'67430',memo:'Maintenance',amount:6064},{account:'67465',memo:'Payroll taxes',amount:1005}
  ]}))
  const sheets = invoiceSheets(drafts,{payDate:'2031-05-18'},'Management','Regular pay period')
  assert.deepEqual(sheets.map(sheet=>sheet.rows[0][0]), ['05.18.2031 PFA','05.18.2031_CON'])
  for (const sheet of sheets) {
    const exported = new ExcelJS.Workbook()
    await exported.xlsx.load(await spreadsheetFile(sheet))
    const data = exported.getWorksheet('Sheet 1')
    assert.deepEqual(data.getRow(1).values.slice(1), sheet.headers)
    assert.equal(data.getCell('B2').value,'Bill')
    assert.deepEqual(['C2','D2','S2'].map(address=>data.getCell(address).value.toISOString().slice(0,10)),
      Array(3).fill('2031-05-18'))
    assert.equal(data.getCell('J2').value,'67430')
    assert.equal(data.getCell('L2').value,60.64)
    assert.equal(data.getCell('T2').value,1)
    assert.equal(data.getCell('U2').value,60.64)
    assert.equal(data.getCell('G3').value,2)
  }
})

test('rebuilds the Working Sheet with reference formulas and separate accounting dates', async () => {
  const {workingSheet, nameKey} = await import('../src/automatic.js')
  const payroll = {start:'2032-02-16',end:'2032-02-29',payDate:'2032-03-05',net:20000,employerCost:25000,
    employees:[{name:'Example, Employee',net:20000,employeeTax:2000,employerTax:3000}]}
  const choices = new Map([[nameKey('Example, Employee'),{allocation:'Split',gl:'67400'}]])
  const working = workingSheet(payroll,choices,'2032-02-29')
  assert.deepEqual(working.issues,[])
  assert.equal(working.sheet.rows[0][4].formula,'C7-D7')
  assert.deepEqual(working.lines.map(line=>line.amount),[10000,10000,2500,2500])
  const book = new ExcelJS.Workbook()
  await book.xlsx.load(await spreadsheetFile(working.sheet))
  assert.equal(book.worksheets[0].getCell('L14').result,0)
  const result = reconcile(working,payroll,[],[],{vendor:'Management'})
  assert.deepEqual(result.issues,[])
  const dated = {...payroll,postingDate:'2032-02-29'}
  assert.equal(journalSheet(dated,'Accrual','').rows[0][0].toISOString().slice(0,10),'2032-02-29')
  const invoice = invoiceSheets(result.drafts,dated,'Management',working.description)[0]
  assert.equal(invoice.rows[0][2].toISOString().slice(0,10),'2032-03-05')
  assert.equal(invoice.rows[0][3].toISOString().slice(0,10),'2032-02-29')
})

test('matches contractor receipts one-to-one without invoicing the receipt twice', async () => {
  const {combineContractorFiles, nameKey} = await import('../src/automatic.js')
  const payment = {payee:'Test, Jane',date:'2032-03-05',amount:5000,file:'contractor.pdf'}
  const receipt = {...payment,payee:'Jane Test',file:'receipt.pdf'}
  const properties = new Map([[nameKey('Jane Test'),'PFA']])
  const matched = combineContractorFiles([payment],[receipt],properties)
  assert.deepEqual(matched.issues,[])
  assert.equal(matched.contractors.length,1)
  assert.equal(matched.contractors[0].receiptFile,'receipt.pdf')
  assert.equal(matched.contractors[0].property,'PFA')
  assert.equal(combineContractorFiles([payment],[{...receipt,amount:5500}],properties).issues.length,1)
})

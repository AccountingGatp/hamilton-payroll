import './style.css'
import { workbook, visibleWorksheets, pdf } from './files.js'
import { workingHeader, readWorking, readGusto, readContractor, readInvoicePrint, readJournal, reconcile, format, sum } from './payroll.js'

import { invoiceProperties, invoiceSheets, journalSheet, spreadsheetFile } from './resman.js'

const $ = id => document.getElementById(id)
const firstFile = id => $(id).files[0]
let book
let workbookRequest = 0
let version = 0
let contractorInputs = []

function cell(tag, text, scope) {
  const element = document.createElement(tag)
  element.textContent = text
  if (scope) element.scope = scope
  return element
}

function invalidate() {
  version++
  $('result').hidden = true
  $('downloads').replaceChildren()
  $('export-status').textContent = ''
  $('status').textContent = ''
  $('run').disabled = !book || !$('sheet').value || !firstFile('gusto')
}
$('form').addEventListener('input', invalidate)

function showWorksheetHelp(sheet) {
  $('sheet-help').textContent = sheet && !workingHeader(sheet)
    ? 'This tab has an unrecognized layout. Select a payroll tab with the Hamilton allocation columns.'
    : 'Choose the tab for the pay date shown on your Gusto report.'
}

$('sheet').addEventListener('change', () => {
  showWorksheetHelp(book?.getWorksheet(Number($('sheet').value)))
  invalidate()
})

$('working').addEventListener('change', async () => {
  const request = ++workbookRequest
  const file = firstFile('working')
  const select = $('sheet')
  const help = $('sheet-help')
  book = null
  select.disabled = true
  select.replaceChildren(new Option(file ? 'Reading workbook…' : 'Select a workbook first', ''))
  help.textContent = file ? 'Loading the workbook tabs…' : 'Upload the Payroll Working Excel file to list its tabs.'
  invalidate()
  if (!file) return
  try {
    const loaded = await workbook(file)
    if (request !== workbookRequest) return
    const sheets = visibleWorksheets(loaded)
    if (!sheets.length) throw new Error('The workbook has no visible worksheets.')
    select.replaceChildren(new Option('Choose a payroll worksheet', ''),
      ...sheets.map(({sheet, isPayroll}) => new Option(
        isPayroll ? sheet.name : sheet.name + ' (layout unrecognized)', String(sheet.id))))
    select.disabled = false
    book = loaded
    if (sheets.length === 1) select.value = String(sheets[0].sheet.id)
    showWorksheetHelp(book.getWorksheet(Number(select.value)))
    invalidate()
  } catch (error) {
    if (request !== workbookRequest) return
    select.replaceChildren(new Option('Workbook unavailable', ''))
    help.textContent = 'Could not load worksheet tabs. ' + (error.message || 'Check the Excel file and select it again.')
  }
})

$('contractor').addEventListener('change', () => {
  contractorInputs = [...$('contractor').files].map(file => {
    const section = document.createElement('fieldset')
    section.append(cell('legend', file.name))
    const property = document.createElement('input')
    const memo = document.createElement('input')
    property.placeholder = 'e.g. PFA'
    memo.placeholder = 'Defaults to the payee on the receipt'
    const propertyLabel = cell('label', 'Property code')
    const memoLabel = cell('label', 'Memo')
    propertyLabel.append(property)
    memoLabel.append(memo)
    section.append(propertyLabel, memoLabel)
    return {file, property, memo, section}
  })
  $('contractor-fields').replaceChildren(...contractorInputs.map(input => input.section))
  invalidate()
})

async function readReceipt({file, property, memo}) {
  const details = {file:file.name,property:property.value,memo:memo.value}
  try {
    return {...readContractor(await pdf(file)),...details}
  } catch (error) {
    throw new Error(file.name + ' · ' + error.message)
  }
}

function makeTable(drafts) {
  const table = document.createElement('table')
  const headings = table.createTHead().insertRow()
  headings.append(...['Property','Type','GL debit','Description','Amount','Reference'].map(text=>cell('th',text,'col')))
  const body = table.createTBody()
  for (const draft of drafts) {
    for (const line of draft.lines) {
      body.insertRow().append(...[draft.property || 'Pending property',draft.type,line.account || 'Unmapped',line.memo,format(line.amount),'']
        .map(text=>cell('td',text)))
    }
    body.insertRow().append(...[draft.property || 'Pending property',draft.type,'','Draft total',format(draft.total),draft.reference]
      .map(text=>cell('th',text)))
  }
  return table
}

function addDownload(label, sheet) {
  const button = cell('button',label)
  button.type = 'button'
  button.className = 'secondary'
  button.addEventListener('click', async () => {
    button.disabled = true
    const exportVersion = version
    $('export-status').textContent = ''
    try {
      const buffer = await spreadsheetFile(sheet)
      if (exportVersion !== version) return
      const url = URL.createObjectURL(new Blob([buffer], {
        type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
      }))
      const link = document.createElement('a')
      link.href = url
      link.download = sheet.filename
      link.click()
      setTimeout(() => URL.revokeObjectURL(url),1000)
    } catch (error) {
      if (exportVersion === version) $('export-status').textContent = 'Could not create the workbook. ' + error.message
    } finally {
      button.disabled = false
    }
  })
  $('downloads').append(button)
}

function showJournal(sheet) {
  const table = document.createElement('table')
  table.createTHead().insertRow().append(...['GL account','Description','Debit','Credit']
    .map(label => cell('th',label,'col')))
  const body = table.createTBody()
  for (const [,gl,description,debit,credit] of sheet.rows) {
    body.insertRow().append(...[gl,description,debit === null ? '' : format(Math.round(debit*100)),
      credit === null ? '' : format(Math.round(credit*100))].map(value => cell('td',value)))
  }
  $('journal-table').replaceChildren(table)
  $('journal-preview').hidden = false
}

$('form').addEventListener('submit',async event=>{
  event.preventDefault()
  if (!book || !$('sheet').value || !firstFile('gusto')) return
  invalidate()
  const runVersion = version
  $('run').disabled = true
  $('status').textContent = 'Reading payroll sources…'
  try {
    const working = readWorking(book.getWorksheet(Number($('sheet').value)))
    const invoiceFile = firstFile('invoices')
    const journalFiles = [...$('journals').files]
    const options = {vendor:$('vendor').value.trim()}
    const basis = $('basis').value
    const accountingBook = $('book').value
    const [gusto,contractors,prints,journals] = await Promise.all([
      pdf(firstFile('gusto')).then(readGusto),
      Promise.all(contractorInputs.map(readReceipt)),
      invoiceFile ? pdf(invoiceFile).then(readInvoicePrint) : [],
      Promise.all(journalFiles.map(async file=>{
        try { return {file:file.name,...readJournal(await pdf(file))} }
        catch (error) { return {file:file.name,error:error.message} }
      }))
    ])
    if (runVersion!==version) return
    const {drafts,issues,employeeIssues} = reconcile(working,gusto,contractors,prints,options)
    const unmapped = [...new Set(drafts.map(draft => draft.property)
      .filter(property => property && !invoiceProperties.includes(property)))]
    if (unmapped.length) issues.push('No ResMan invoice export is configured for ' + unmapped.join(', ') + '.')
    if (!issues.length) {
      for (const sheet of invoiceSheets(drafts,gusto,options.vendor,working.description)) {
        addDownload('Download ' + sheet.filename.split('-')[1] + ' invoices',sheet)
      }
    }
    $('journal-preview').hidden = true
    if (!employeeIssues.length) {
      if (!basis) issues.push('Select Cash or Accrual and reconcile again to export the JMB 0801 journal entry.')
      else {
        try {
          const sheet = journalSheet(gusto,basis,accountingBook)
          showJournal(sheet)
          addDownload('Download JMB 0801 journal entry',sheet)
        } catch (error) {
          issues.push(error.message)
        }
      }
    }
    $('result').hidden = false
    $('period').textContent = 'Gusto pay date '+gusto.payDate+' · '+$('sheet').selectedOptions[0].text
    $('metrics').replaceChildren(...[
      ['Gusto net pay',gusto.net],['Workbook tax allocation',working.totalTax],
      ['Gusto employer cost',gusto.employerCost],['Employee draft difference',sum(working.lines)-gusto.employerCost]
    ].map(([label,value])=>{
      const tile = cell('div','')
      tile.className = 'stat'
      tile.append(cell('strong',format(value)),cell('span',label))
      return tile
    }))
    $('issues').replaceChildren(...issues.map(issue=>cell('li',issue)))
    $('table').replaceChildren(makeTable(drafts))
    $('refs').hidden = !journals.length
    $('references').replaceChildren(...journals.map(item=>cell('li',item.file+' · '+(item.error ||
      [item.date,format(item.debit)+' debit',format(item.credit)+' credit',item.debit===item.credit?'Balanced':'Out of balance',
        item.date===gusto.payDate?'Reference only':'Different date · reference only'].join(' · ')))))
    $('status').textContent = issues.length ? 'Review the notes below for any pending exports.' : 'Payroll reconciled.'
  } catch (error) {
    if (runVersion===version) $('status').textContent = error.message
  } finally {
    if (runVersion===version) $('run').disabled = false
  }
})

document.getElementById('open-sop').addEventListener('click', () => document.getElementById('sop').showModal())
document.getElementById('close-sop').addEventListener('click', () => document.getElementById('sop').close())

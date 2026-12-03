import './style.css'
import { pdf } from './files.js'
import { reconcile, format, sum } from './payroll.js'
import { extractPayroll, workingSheet, extractContractor, combineContractorFiles, nameKey, presets } from './automatic.js'
import { invoiceSheets, journalSheet, spreadsheetFile } from './resman.js'

const $ = id => document.getElementById(id)
let payroll
let version = 0
let reportRequest = 0
let contractorRequest = 0
let loadingContractors = false
let contractorIssues = []
let paymentFiles = []
let receiptFiles = []
const allocationInputs = new Map()
const contractorInputs = new Map()
const storageKey = 'hamilton-payroll-employee-allocations-v1'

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
  $('run').disabled = !payroll || !$('period-select').value || loadingContractors
}
$('form').addEventListener('input', invalidate)

function dropdown(entries, selected, label) {
  const select = document.createElement('select')
  select.setAttribute('aria-label',label)
  select.replaceChildren(new Option('Select…',''), ...entries.map(([value,text])=>new Option(text,value)))
  select.value = selected || ''
  return select
}

function showEmployees() {
  allocationInputs.clear()
  const table = document.createElement('table')
  table.createTHead().insertRow().append(...['Employee','Net pay','Payroll tax','Property allocation','Payroll GL']
    .map(label=>cell('th',label,'col')))
  const body = table.createTBody()
  let stored = {}
  try { stored = JSON.parse(localStorage.getItem(storageKey)) || {} } catch {}
  for (const employee of payroll.employees) {
    const key = nameKey(employee.name)
    const allocation = dropdown(presets,stored[key]?.allocation,'Allocation for '+employee.name)
    const gl = dropdown([['67430','67430 · Maintenance'],['67400','67400 · Leasing or management']],
      stored[key]?.gl || employee.gl,'GL for '+employee.name)
    const row = body.insertRow()
    row.append(...[employee.name,format(employee.net),format(employee.employeeTax+employee.employerTax)].map(text=>cell('td',text)))
    row.insertCell().append(allocation)
    row.insertCell().append(gl)
    allocationInputs.set(key,{allocation,gl})
  }
  $('employee-fields').replaceChildren(table)
  $('review-controls').hidden = false
}

$('gusto').addEventListener('change', async () => {
  const request = ++reportRequest
  const file = $('gusto').files[0]
  const period = $('period-select')
  payroll = null
  period.disabled = true
  period.replaceChildren(new Option('Upload the Gusto report first',''))
  $('review-controls').hidden = true
  $('posting').value = ''
  $('status').textContent = ''
  invalidate()
  if (!file) return
  $('status').textContent = 'Reading the Gusto report…'
  try {
    const result = extractPayroll(await pdf(file))
    if (request !== reportRequest) return
    payroll = result
    period.append(new Option(result.start+' to '+result.end+' · Pay day '+result.payDate,result.payDate))
    period.disabled = false
    showEmployees()
    $('status').textContent = 'Select the payroll period and confirm the allocations.'
  } catch (error) {
    if (request===reportRequest) $('status').textContent = error.message
  }
})

$('period-select').addEventListener('change', () => {
  $('posting').value = $('period-select').value
  invalidate()
})

async function readContractorInputs() {
  const request = ++contractorRequest
  loadingContractors = true
  invalidate()
  $('status').textContent = 'Reading contractor documents…'
  const load = input => Promise.all([...$(input).files].map(async file=>{
    try { return {document:extractContractor(await pdf(file),file.name)} }
    catch (error) { return {issue:file.name+' · '+error.message} }
  }))
  const [files,receipts] = await Promise.all([load('contractor'),load('receipts')])
  if (request!==contractorRequest) return
  contractorIssues = [...files,...receipts].flatMap(item=>item.issue?[item.issue]:[])
  paymentFiles = files.flatMap(item=>item.document?[item.document]:[])
  receiptFiles = receipts.flatMap(item=>item.document?[item.document]:[])
  const documents = combineContractorFiles(paymentFiles,receiptFiles,new Map())
  contractorInputs.clear()
  $('contractor-fields').replaceChildren(...documents.contractors.map(item=>{
    const key = nameKey(item.payee)
    const section = document.createElement('fieldset')
    section.append(cell('legend',item.payee+' · '+format(item.amount)))
    const control = contractorInputs.get(key)
    if (control) {
      section.append(cell('p','Uses the property selected for '+item.payee+'.'))
    } else {
      const label = cell('label','Contractor property')
      const property = dropdown([['PFA','PFA'],['CON','CON']],'','Property for '+item.payee)
      label.append(property)
      contractorInputs.set(key,property)
      section.append(label)
    }
    section.append(cell('p',item.receiptFile ? 'Payment receipt: '+item.receiptFile : 'Contractor file: '+item.file))
    return section
  }))
  loadingContractors = false
  $('status').textContent = [...contractorIssues,...documents.issues].join(' ')
  invalidate()
}
for (const input of ['contractor','receipts']) $(input).addEventListener('change',readContractorInputs)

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

$('form').addEventListener('submit', event=>{
  event.preventDefault()
  if (!payroll || $('period-select').value!==payroll.payDate || loadingContractors) return
  invalidate()
  const selections = new Map([...allocationInputs].map(([key,inputs])=>[key,{
    allocation:inputs.allocation.value,gl:inputs.gl.value
  }]))
  const postingDate = $('posting').value
  const gusto = {...payroll,postingDate}
  const working = workingSheet(payroll,selections,postingDate)
  const properties = new Map([...contractorInputs].map(([key,input])=>[key,input.value]))
  const documents = combineContractorFiles(paymentFiles,receiptFiles,properties)
  const vendor = $('vendor').value.trim()
  const {drafts,issues,employeeIssues} = reconcile(working,gusto,documents.contractors,[],{vendor})
  issues.push(...contractorIssues,...documents.issues)
  $('journal-preview').hidden = true
  if (!employeeIssues.length) {
    if (documents.contractors.length) working.sheet.additionalSheets = [{
      name:'Contractor working',
      headers:['Payee','Payment Date','Property','Amount','Source File','Matched Payment Receipt'],
      dateColumns:[2],moneyColumns:[4],
      rows:documents.contractors.map(item=>[item.payee,item.date,item.property || 'Pending',item.amount/100,item.file,item.receiptFile])
    }]
    addDownload('Payroll Working Sheet (.xlsx)',working.sheet)
    try {
      const journal = journalSheet(gusto,'Accrual',$('book').value)
      showJournal(journal)
      addDownload('JMB 0801 General Entry (.xlsx)',journal)
    } catch (error) { issues.push(error.message) }
    if ($('remember').checked) {
      try {
        const previous = JSON.parse(localStorage.getItem(storageKey)) || {}
        localStorage.setItem(storageKey,JSON.stringify({...previous,...Object.fromEntries(selections)}))
      } catch { issues.push('Unable to remember the allocations in this browser.') }
    }
  }
  if (!issues.length) {
    for (const sheet of invoiceSheets(drafts,gusto,vendor,working.description)) {
      addDownload(sheet.filename.split('-')[1]+' ResMan invoices (.xlsx)',sheet)
    }
  }
  if (!$('downloads').children.length) $('export-status').textContent = 'Resolve the items above to enable downloads.'
  $('result').hidden = false
  $('period').textContent = working.description+' · Accounting date '+postingDate
  $('issues').replaceChildren(...issues.map(issue=>cell('li',issue)))
  $('table').replaceChildren(makeTable(drafts))
  $('metrics').replaceChildren(...[
    ['Gusto net pay',gusto.net],['Payroll taxes',working.totalTax],
    ['Gusto employer cost',gusto.employerCost],['Allocation difference',sum(working.lines)-gusto.employerCost]
  ].map(([label,value])=>{
    const tile = cell('div','')
    tile.className = 'stat'
    tile.append(cell('strong',format(value)),cell('span',label))
    return tile
  }))
  $('status').textContent = issues.length ? 'Review the items below before exporting.' : 'Payroll reconciled.'
})

$('open-sop').addEventListener('click', () => $('sop').showModal())
$('close-sop').addEventListener('click', () => $('sop').close())

import './style.css'
import Papa from 'papaparse'
import { workbook, pdf } from './files.js'
import { workingHeader, readWorking, readGusto, readContractor, readInvoicePrint, readJournal, reconcile, format, sum } from './payroll.js'

const $ = id => document.getElementById(id)
const firstFile = id => $(id).files[0]
let book
let loading = false
let version = 0

function cell(tag, text, scope) {
  const element = document.createElement(tag)
  element.textContent = text
  if (scope) element.scope = scope
  return element
}

function invalidate() {
  version++
  $('result').hidden = true
  $('download').onclick = null
  $('status').textContent = ''
  $('run').disabled = loading || !book
}
$('form').addEventListener('input', invalidate)

$('working').addEventListener('change', async () => {
  const file = firstFile('working')
  book = null
  loading = Boolean(file)
  $('sheet').disabled = true
  $('sheet').replaceChildren(new Option('Choose a payroll worksheet',''))
  invalidate()
  if (!file) return
  $('status').textContent = 'Reading payroll workbook…'
  try {
    const loaded = await workbook(file)
    if (file !== firstFile('working')) return
    const sheets = loaded.worksheets.filter(sheet=>sheet.state==='visible' &&
      workingHeader(sheet))
    if (!sheets.length) throw new Error('No Hamilton pay-period worksheets found.')
    $('sheet').replaceChildren(new Option('Choose a payroll worksheet',''),
      ...sheets.slice().reverse().map(sheet=>new Option(sheet.name,String(sheet.id))))
    book = loaded
    $('sheet').disabled = false
    $('status').textContent = 'Select the worksheet for the pay date shown on the Gusto report.'
  } catch (error) {
    if (file === firstFile('working')) $('status').textContent = error.message
  } finally {
    if (file === firstFile('working')) {
      loading = false
      $('run').disabled = !book
    }
  }
})

function makeTable(drafts) {
  const table = document.createElement('table')
  const headings = table.createTHead().insertRow()
  headings.append(...['Property','Type','GL debit','Description','Amount','Reference'].map(text=>cell('th',text,'col')))
  const body = table.createTBody()
  for (const draft of drafts) {
    for (const line of draft.lines) {
      body.insertRow().append(...[draft.property,draft.type,line.account || 'Unmapped',line.memo,format(line.amount),'']
        .map(text=>cell('td',text)))
    }
    body.insertRow().append(...[draft.property,draft.type,'','Draft total',format(draft.total),draft.reference]
      .map(text=>cell('th',text)))
  }
  return table
}

function download(drafts,payDate,vendor) {
  const rows = drafts.flatMap(({property,type,lines}) => lines.map(line=>[
    payDate,vendor,property,[payDate,property,type==='Contractor payment'?'Contractor':'Payroll'].join('-'),
    type,line.account,'20000',line.memo,(line.amount/100).toFixed(2),line.source
  ]))
  const headings = ['Invoice date','Vendor','Property','Draft reference','Type','GL debit','GL credit','Description','Amount','Source']
  const csv = Papa.unparse([headings,...rows],{escapeFormulae:true})
  const url = URL.createObjectURL(new Blob(['\uFEFF'+csv],{type:'text/csv;charset=utf-8'}))
  const link = document.createElement('a')
  link.href = url
  link.download = 'Hamilton-payroll-drafts-'+payDate+'.csv'
  link.click()
  setTimeout(()=>URL.revokeObjectURL(url),1000)
}

$('form').addEventListener('submit',async event=>{
  event.preventDefault()
  if (!book || loading) return
  invalidate()
  const runVersion = version
  $('run').disabled = true
  $('status').textContent = 'Reading payroll sources…'
  try {
    const working = readWorking(book.getWorksheet(Number($('sheet').value)))
    const contractorFile = firstFile('contractor')
    const invoiceFile = firstFile('invoices')
    const journalFiles = [...$('journals').files]
    const options = {property:$('property').value,memo:$('memo').value,vendor:$('vendor').value.trim()}
    const [gusto,contractor,prints,journals] = await Promise.all([
      pdf(firstFile('gusto')).then(readGusto),
      contractorFile ? pdf(contractorFile).then(readContractor) : null,
      invoiceFile ? pdf(invoiceFile).then(readInvoicePrint) : [],
      Promise.all(journalFiles.map(async file=>{
        try { return {file:file.name,...readJournal(await pdf(file))} }
        catch (error) { return {file:file.name,error:error.message} }
      }))
    ])
    if (runVersion!==version) return
    const {drafts,issues} = reconcile(working,gusto,contractor,prints,options)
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
      [item.date,format(item.debit)+' debit',format(item.credit)+' credit',item.debit===item.credit?'Balanced':'Out of balance'].join(' · ')))))
    $('download').disabled = Boolean(issues.length)
    if (!issues.length) $('download').onclick = ()=>download(drafts,gusto.payDate,options.vendor)
    $('status').textContent = issues.length ? 'Review the differences below before exporting.' : 'Payroll reconciled.'
  } catch (error) {
    if (runVersion===version) $('status').textContent = error.message
  } finally {
    if (runVersion===version) $('run').disabled = false
  }
})

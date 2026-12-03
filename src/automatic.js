import {dateKey, readGusto, readContractor} from './payroll.js'

export const presets = [
  ['CON','100% CON',1], ['PFA','100% PFA',0], ['Split','50% CON / 50% PFA',0.5]
]
export const nameKey = value => String(value ?? '').toLowerCase().match(/\p{L}+/gu)?.sort().join(' ') ?? ''

function findCell(row, min, max, pattern) {
  return row.cells?.find(cell => cell.x>=min && cell.x<max && pattern.test(cell.text))?.text
}
const money = value => value == null ? null : Math.round(Number(value.replace(/[$,]/g,''))*100)
const valueAt = (row,min,max) => money(findCell(row,min,max,/^-?\$[\d,]+\.\d{2}$/))

function readEmployee(block, name) {
  const netRow = block.find(row=>findCell(row,675,720,/^Net Pay$/i))
  const employeeTaxRow = block.find(row=>findCell(row,497,550,/^Total$/i))
  const employerTaxRow = block.find(row=>findCell(row,593,640,/^Total$/i))
  const costStart = block.findIndex(row=>findCell(row,675,720,/^Employer(?: Cost)?$/i))
  const costEnd = block.findIndex((row,i)=>i>costStart && findCell(row,675,720,/^Cost$/i))
  const costRows = costStart<0 ? [] : block.slice(costStart,costEnd<0 ? costStart+1 : costEnd+1)
  const gross = block.find(row=>findCell(row,185,220,/^Gross$/i))
  if (!netRow && gross && valueAt(gross,280,325)===0) return null
  const net = netRow ? valueAt(netRow,710,790) : null
  const cost = costRows.map(row=>valueAt(row,710,790)).find(value=>value!==null)
  const employeeTax = employeeTaxRow ? valueAt(employeeTaxRow,563,593) : null
  const employerTax = employerTaxRow ? valueAt(employerTaxRow,642,675) : null
  if (!name || net===null || cost===undefined || employeeTax===null || employerTax===null) {
    throw new Error('Could not verify the pay and taxes for ' + (name || 'an employee') + ' in the Gusto PDF.')
  }
  if (net<0 || employeeTax<0 || employerTax<0 || net+employeeTax+employerTax!==cost) {
    throw new Error(name + ' has pay or deductions that require a separate allocation rule.')
  }
  if (block.some(row=>findCell(row,187,242,/\b(?:bonus|commission)\b/i))) {
    throw new Error(name + ' has a bonus or commission. This run needs the corresponding allocation rule.')
  }
  const role = block.map(row=>findCell(row,24,85,/\b(maintenance|leasing|manager)\b/i)).find(Boolean)
  return {name,net,employeeTax,employerTax,gl:role && /maintenance/i.test(role) ? '67430' : role ? '67400' : ''}
}

export function extractPayroll(pages) {
  const gusto = readGusto(pages)
  const rows = pages.flat()
  const datePair = rows.map(row=>row.join(' ').match(/pay(?:roll)? period\s*:\s*(\d{1,2}\/\d{1,2}\/\d{2,4})\s*[-–]\s*(\d{1,2}\/\d{1,2}\/\d{2,4})/i))
    .find(Boolean)
  const start = dateKey(datePair?.[1])
  const end = dateKey(datePair?.[2])
  if (!start || !end || start>end || end>gusto.payDate) throw new Error('Could not verify the payroll period dates in the Gusto report.')
  const stops = []
  for (const [i,row] of rows.entries()) {
    if (findCell(row,83,136,/^(paid by|salary)/i)) {
      const page = pages.find(p=>p.includes(row))
      const index = page.indexOf(row)
      const nearby = page.slice(Math.max(0,index-2),index+3).filter(line=>Math.abs(line.y-row.y)<=11)
      const nameRow = nearby.find(line=>findCell(line,24,87,/^[\p{L}][\p{L} .'-]+,\s*[\p{L}]/u))
      let name = nameRow && findCell(nameRow,24,87,/^[\p{L}][\p{L} .'-]+,\s*[\p{L}]/u)
      const prefix = nameRow && nearby.find(line=>line.y>nameRow.y && line.y-nameRow.y<=10 && findCell(line,24,87,/^[\p{L}'-]+$/u))
      if (prefix && name) name = findCell(prefix,24,87,/^[\p{L}'-]+$/u)+' '+name
      stops.push({i,name})
    } else if (row.includes('Payroll Totals')) stops.push({i})
  }
  if (!stops.length || stops.at(-1).name) throw new Error('Could not identify the employee detail and totals in the Gusto report.')
  const employees = stops.slice(0,-1).map((entry,i)=>readEmployee(rows.slice(entry.i,stops[i+1].i),entry.name)).filter(Boolean)
  const totals = employees.reduce((result,e)=>[result[0]+e.net,result[1]+e.net+e.employeeTax+e.employerTax],[0,0])
  if (!employees.length || new Set(employees.map(e=>nameKey(e.name))).size!==employees.length ||
      totals[0]!==gusto.net || totals[1]!==gusto.employerCost) {
    throw new Error('The individual pay and tax totals do not reconcile to the Gusto summary. Review the source report.')
  }
  return {...gusto,start,end,employees}
}

export function workingSheet(payroll, selections, postingDate = payroll.payDate) {
  const issues = []
  const lines = []
  const taxes = {CON:0,PFA:0}
  const dateLabel = date => date.split('-').slice(1).concat(date.slice(0,4)).join('/')
  const description = 'Regular Pay period: '+dateLabel(payroll.start)+' - '+dateLabel(payroll.end)+' Pay day: '+dateLabel(payroll.payDate)
  const first = 7
  const last = first+payroll.employees.length-1
  const subtotal = last+1
  const ordered = [...payroll.employees].sort((a,b)=>{
    const group = person => selections.get(nameKey(person.name))?.allocation==='Split' ? 2 :
      selections.get(nameKey(person.name))?.allocation==='PFA' ? 1 : 0
    return group(a)-group(b)
  })
  const worksheetRows = ordered.map((employee,index)=>{
    const row = first+index
    const selection = selections.get(nameKey(employee.name))
    const preset = presets.find(([id])=>id===selection?.allocation)
    const rate = preset?.[2]
    const gl = selection?.gl
    const tax = employee.employeeTax+employee.employerTax
    const amount = (formula,result)=>({formula,result})
    if (rate===undefined || !['67400','67430'].includes(gl)) issues.push('Confirm property allocation and payroll GL for '+employee.name+'.')
    const split = total=>[Math.round(total*(rate??0)),total-Math.round(total*(rate??0))]
    const [conPay,pfaPay] = split(employee.net)
    const [conTax,pfaTax] = split(tax)
    if (rate!==undefined && ((employee.net*rate)%1 || (tax*rate)%1)) {
      issues.push(employee.name+' has a fractional-cent split. Confirm the rounding rule before exporting.')
    }
    if (rate!==undefined && gl) {
      for (const [property,wages,propertyTax] of [['CON',conPay,conTax],['PFA',pfaPay,pfaTax]]) {
        if (wages) lines.push({property,account:gl,memo:employee.name,amount:wages})
        taxes[property]+=propertyTax
      }
    }
    return [preset?.[1],employee.name,employee.net/100,0,amount('C'+row+'-D'+row,employee.net/100),
      amount('IFERROR(E'+row+'/$E$'+subtotal+'*100,0)',employee.net/payroll.net*100),
      amount('P'+row+'+Q'+row,tax/100),null,null,
      rate===undefined ? null : amount('ROUND(E'+row+'*'+rate+',2)',conPay/100),
      rate===undefined ? null : amount('ROUND(G'+row+'*'+rate+',2)',conTax/100),null,null,
      rate===undefined ? null : amount('E'+row+'-J'+row,pfaPay/100),
      rate===undefined ? null : amount('G'+row+'-K'+row,pfaTax/100),
      employee.employeeTax/100,employee.employerTax/100]
  })
  for (const property of ['CON','PFA']) if (taxes[property]) lines.push({property,account:'67465',memo:'Payroll taxes',amount:taxes[property]})
  const headers = ['Allocation','Employee','Regular (Check Amt)','Bonus/Commission','Payroll expense after bonus',
    'Ratio (%)','Payroll tax','100% Payroll Exp','100% Payroll Tax','100% Payroll Exp','100% Payroll Tax',
    '100% Payroll Exp','100% Payroll Tax','100% Payroll Exp','100% Payroll Tax','Employee tax','Employer tax']
  const sumColumn = (column, index) => ({
    formula:'SUM('+column+first+':'+column+last+')',
    result:worksheetRows.reduce((total,row)=>total+(row[index]?.result??row[index]??0),0)
  })
  const totals = ['', 'Total', ...'CDEFGHIJKLMNOPQ'.split('').map((column,i)=>sumColumn(column,i+2))]
  const summary = []
  for (const [property,payColumn,taxColumn,payIndex,taxIndex] of [
    ['CON','J','K',9,10], ['PFA','N','O',13,14]
  ]) {
    const amount = totals[payIndex].result+totals[taxIndex].result
    summary.push([...Array(10).fill(null),property,{formula:payColumn+subtotal+'+'+taxColumn+subtotal,result:amount}])
  }
  const summaryTotal = summary.reduce((total,row)=>total+row[11].result,0)
  const firstSummary = subtotal+2
  summary.push(
    [...Array(10).fill(null),'Total property allocation',{formula:'SUM(L'+firstSummary+':L'+(firstSummary+1)+')',result:summaryTotal}],
    [...Array(10).fill(null),'Total employer cost',payroll.employerCost/100],
    [...Array(10).fill(null),'Difference',{formula:'ROUND(L'+(firstSummary+3)+'-L'+(firstSummary+2)+',2)',
      result:Math.round((payroll.employerCost/100-summaryTotal)*100)/100}]
  )
  return {
    payDate:payroll.payDate,description,checkTotal:payroll.net,totalTax:payroll.employerCost-payroll.net,issues,lines,
    sheet:{filename:'Hamilton-Payroll-Working-'+payroll.payDate+'.xlsx',name:payroll.payDate,headingRow:6,
      headers,dateColumns:[],moneyColumns:[3,4,5,7,8,9,10,11,12,13,14,15,16,17],
      preamble:[[],[description],['Accounting date',postingDate],[null,null,null,null,null,null,null,'OCO',null,'CON',null,'HPA/ JMB',null,'PFA'],[]],
      rows:[...worksheetRows,totals,[],...summary]}
  }
}

export function combineContractorFiles(payments, receipts, properties) {
  const results = new Map()
  const issues = []
  for (const [index, files] of [payments,receipts].entries()) {
    const seen = new Set()
    for (const file of files) {
      const name = nameKey(file.payee)
      if (!name) { issues.push('No contractor name found in '+file.file+'.'); continue }
      const id = JSON.stringify([name,file.date,file.amount])
      if (seen.has(id)) { issues.push('Possible duplicate contractor document: '+file.file+'.'); continue }
      seen.add(id)
      if (index===1 && payments.length && !results.has(id)) {
        issues.push('Receipt does not match a Contractor File by payee, date and amount: '+file.file+'.')
        continue
      }
      const prior = results.get(id)
      if (prior) prior.receiptFile = file.file
      else results.set(id,{...file,property:properties.get(name),receiptFile:index===1 ? file.file : ''})
    }
  }
  return {contractors:[...results.values()],issues}
}

export const extractContractor = (pages,file) => ({...readContractor(pages),file})

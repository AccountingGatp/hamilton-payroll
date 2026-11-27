import { readDocument, workingHeader } from './payroll.js'
export async function workbook(file) {
  const {default:ExcelJS} = await import('exceljs/dist/exceljs.min.js')
  const book = new ExcelJS.Workbook()
  await book.xlsx.load(await file.arrayBuffer())
  return book
}
export function visibleWorksheets(book) {
  return book.worksheets.filter(sheet => sheet.state === 'visible').reverse()
    .map(sheet => ({ sheet, isPayroll: Boolean(workingHeader(sheet)) }))
}

export async function pdf(file) {
  const [{getDocument,GlobalWorkerOptions},{default:workerUrl}] = await Promise.all([
    import('pdfjs-dist'),import('pdfjs-dist/build/pdf.worker.min.mjs?url')
  ])
  GlobalWorkerOptions.workerSrc = workerUrl
  const task = getDocument({data:new Uint8Array(await file.arrayBuffer()),isEvalSupported:false})
  try { return await readDocument(await task.promise) }
  finally { await task.destroy() }
}

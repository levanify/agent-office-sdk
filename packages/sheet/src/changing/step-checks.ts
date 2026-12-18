import type { SheetId } from '../model/ids.ts'
import type { WorkbookReader } from '../model/workbook.ts'
import type { Step } from './step.ts'

export interface Why { readonly reason: 'deleted' | 'exists'; readonly message: string }
const gone = (message: string): Why => ({ reason: 'deleted', message }), there = (message: string): Why => ({ reason: 'exists', message })

export function whyNotBack(book: WorkbookReader, steps: readonly Step[]): Why | undefined {
  const coming = new Set<string>(), leaving = new Set<SheetId>(), sheets = new Set<SheetId>(book.sheets.map((s) => s.id))
  const known = (sheet: SheetId, way: 'rows' | 'columns', key: number): boolean => coming.has(`${sheet}/${way}/${key}`) || coming.has(sheet)
  for (const step of steps) {
    if (step.do === 'sheetIn') {
      if (sheets.has(step.sheet.id)) return there(`The sheet ${step.sheet.name} is there already`)
      if (book.sheets.some((s) => !leaving.has(s.id) && s.name.toLowerCase() === step.sheet.name.toLowerCase())) return there(`Another sheet is called ${step.sheet.name} now. Rename that one first`)
      sheets.add(step.sheet.id)
      coming.add(step.sheet.id)
      continue
    }
    if (!('sheet' in step)) continue
    if (!sheets.has(step.sheet)) return gone('That sheet is not there any more')
    const sheet = book.sheet(step.sheet)
    if (step.do === 'sheetOut') {
      if (book.sheets.filter((s) => s.id !== step.sheet && s.visibility === 'visible').length === 0) return gone('That is the last sheet that can be seen')
      sheets.delete(step.sheet)
      leaving.add(step.sheet)
      continue
    }
    if (step.do === 'self' && step.from.name !== step.to.name && book.sheets.some((s) => s.id !== step.sheet && s.name.toLowerCase() === step.to.name.toLowerCase())) return there(`Another sheet is called ${step.to.name} now`)
    if (sheet === undefined) continue
    if (step.do === 'rowsIn') for (const run of step.rows) {
      if (sheet.rows.positionOf(run.first) !== undefined) return there('Those rows are there already')
      if (sheet.rows.orderOf(run.first) === undefined && sheet.rows.orderOf(step.before) === undefined) return gone('The place of those rows is not there any more')
      for (let i = 0; i < run.count; i++) coming.add(`${step.sheet}/rows/${run.first + i}`)
    }
    if (step.do === 'columnsIn') for (const run of step.columns) {
      if (sheet.columns.positionOf(run.first) !== undefined) return there('Those columns are there already')
      if (sheet.columns.orderOf(run.first) === undefined && sheet.columns.orderOf(step.before) === undefined) return gone('The place of those columns is not there any more')
      for (let i = 0; i < run.count; i++) coming.add(`${step.sheet}/columns/${run.first + i}`)
    }
    if (step.do === 'rowsOut' && step.rows.some((run) => sheet.rows.positionOf(run.first) === undefined)) return gone('Those rows are not there any more')
    if (step.do === 'columnsOut' && step.columns.some((run) => sheet.columns.positionOf(run.first) === undefined)) return gone('Those columns are not there any more')
    if (step.do === 'cells' && step.cells.some((c) => sheet.rows.positionOf(c.row) === undefined && !known(step.sheet, 'rows', c.row) || sheet.columns.positionOf(c.column) === undefined && !known(step.sheet, 'columns', c.column))) return gone('A cell is not there any more')
  }
  return undefined
}

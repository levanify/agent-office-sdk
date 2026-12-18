import type { CellReply } from '@office/core'
import { storeFormula } from '../calculator/formula-text.ts'
import { quotedSheet } from '../model/address.ts'
import { shownValue, type Cell } from '../model/cell.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import { withoutNoise } from '../values/rounding.ts'
import { cellReply } from './cell-reply.ts'
import { cellName } from './places.ts'

export interface Difference { readonly place: string; readonly before?: CellReply; readonly after?: CellReply; readonly textBefore?: string; readonly textAfter?: string }
const isEmpty = (cell: Cell | undefined): boolean => cell === undefined || cell.formula === undefined && cell.typed === null && cell.spilledFrom === undefined
function sameContent(a: Cell | undefined, b: Cell | undefined): boolean {
  if (a === b || isEmpty(a) && isEmpty(b)) return true
  if (a === undefined || b === undefined || isEmpty(a) !== isEmpty(b) || (a.formula === undefined) !== (b.formula === undefined)) return false
  const same = JSON.stringify(withoutNoise(shownValue(a))) === JSON.stringify(withoutNoise(shownValue(b))) && doubt(a) === doubt(b)
  return same && (a.formula === undefined || b.formula === undefined || a.formula === b.formula || storeFormula(a.formula).text === storeFormula(b.formula).text)
}
const doubt = (cell: Cell): string => (cell.result?.state === 'calculated' || cell.result?.state === 'saved' ? 'worked out' : cell.result?.state ?? 'typed')
export function differencesOf(before: WorkbookReader, after: WorkbookReader): readonly Difference[] {
  const found: Difference[] = before.title === after.title ? [] : [{ place: 'the title', textBefore: before.title, textAfter: after.title }]
  for (const sheet of after.sheets) if (before.sheet(sheet.id) === undefined) found.push({ place: quotedSheet(sheet.name), textAfter: `A new sheet: ${sheet.name}` })
  for (const old of before.sheets) {
    const now = after.sheet(old.id)
    if (now === undefined) { found.push({ place: quotedSheet(old.name), textBefore: `The sheet ${old.name}` }); continue }
    if (now.name !== old.name) found.push({ place: quotedSheet(now.name), textBefore: old.name, textAfter: now.name })
    for (const one of inSheet(before, old, after, now)) found.push(one)
  }
  return found
}
function inSheet(before: WorkbookReader, old: SheetReader, after: WorkbookReader, now: SheetReader): readonly Difference[] {
  const found: { readonly row: number; readonly column: number; readonly difference: Difference }[] = []
  const look = (row: Parameters<SheetReader['cell']>[0], column: Parameters<SheetReader['cell']>[1], a: Cell | undefined, b: Cell | undefined): void => {
    if (sameContent(a, b)) return
    const r = now.rows.positionOf(row), c = now.columns.positionOf(column), oldRow = old.rows.positionOf(row), oldColumn = old.columns.positionOf(column), was = isEmpty(a) || oldRow === undefined || oldColumn === undefined ? undefined : cellReply(before, { sheet: old, row: oldRow, column: oldColumn }, a)
    const place = r !== undefined && c !== undefined ? cellName(now, r, c) : `${cellName(old, oldRow ?? 1, oldColumn ?? 1)} before`, is = isEmpty(b) || r === undefined || c === undefined ? undefined : cellReply(after, { sheet: now, row: r, column: c }, b)
    if (was !== undefined || is !== undefined) found.push({ row: r ?? oldRow ?? 0, column: c ?? oldColumn ?? 0, difference: { place, ...(was === undefined ? {} : { before: was }), ...(is === undefined ? {} : { after: is }) } })
  }
  for (const [row, line] of old.filledRows) for (const [column, cell] of line) look(row, column, cell, now.cell(row, column))
  for (const [row, line] of now.filledRows) for (const [column, cell] of line) if (old.cell(row, column) === undefined) look(row, column, undefined, cell)
  return found.sort((a, b) => (a.row === b.row ? a.column - b.column : a.row - b.row)).map((f) => f.difference)
}

import { NumberFormats } from '@office/draw'
import { quotedSheet, writeBox, type Box } from '../model/address.ts'
import { shownValue } from '../model/cell.ts'
import type { SheetId } from '../model/ids.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import { boxOfReference } from '../calculator/formula-reference.ts'
import { loadFormula, referencesIn } from '../calculator/formula-text.ts'
import { spotOfKeys, type SpotKeys } from './choice-keys.ts'
import type { Slow } from './slowly.ts'
import type { Spot } from './states/choosing.ts'
import { keysOfNumber } from './waiting-marks.ts'
import type { WaitingCells } from './waiting-cells.ts'

export interface Traced { readonly sheet: SheetId; readonly box: Box; readonly address: string; readonly shown: string; readonly label: string }
const textAt = (book: WorkbookReader, sheet: SheetReader, { row, column }: Spot): string => {
  const r = sheet.rows.keyAt(row), c = sheet.columns.keyAt(column), cell = r === undefined || c === undefined ? undefined : sheet.cell(r, c), value = shownValue(cell)
  return value === null ? '' : typeof value === 'object' ? value.error : new NumberFormats({ date1904: book.calculation.date1904 }).show(value, book.style(cell?.style ?? 0).numberFormat).text
}
export function labelOf(sheet: SheetReader, at: Spot): string {
  const key = sheet.rows.keyAt(at.row), texts = key === undefined ? [] : [...sheet.cellsIn(key) ?? []].flatMap(([column, cell]) => { const position = sheet.columns.positionOf(column), value = shownValue(cell); return typeof value === 'string' && value.trim() !== '' && position !== undefined && position < at.column ? [{ position, value }] : [] })
  return texts.reduce<{ readonly position: number; readonly value: string } | undefined>((best, one) => (best === undefined || one.position < best.position ? one : best), undefined)?.value.trim() ?? ''
}
function traced(book: WorkbookReader, home: SheetId, sheet: SheetReader, box: Box): Traced {
  const many = (box.toRow - box.fromRow + 1) * (box.toColumn - box.fromColumn + 1), first = { row: box.fromRow, column: box.fromColumn }
  return { sheet: sheet.id, box, address: `${sheet.id === home ? '' : `${quotedSheet(sheet.name)}!`}${writeBox(box)}`, shown: many === 1 ? textAt(book, sheet, first) : `${new Intl.NumberFormat('en').format(many)} cells`, label: labelOf(sheet, first) }
}
export function inputsOf(book: WorkbookReader, sheet: SheetReader, at: Spot): readonly Traced[] {
  const row = sheet.rows.keyAt(at.row), column = sheet.columns.keyAt(at.column), formula = row === undefined || column === undefined ? undefined : sheet.cell(row, column)?.formula, found = new Map<string, Traced>()
  if (formula === undefined) return []
  const words = formula.parts.filter((p) => typeof p === 'string').join(' ').toLowerCase(), named = book.names.filter((n) => (n.sheet === undefined || n.sheet === sheet.id) && words.split(/[^\w.\\]+/).includes(n.name.toLowerCase())).flatMap((n) => referencesIn(loadFormula(n.means)))
  for (const reference of [...referencesIn(formula), ...named]) {
    const on = reference.sheet === undefined ? sheet : book.sheet(reference.sheet), box = on === undefined ? undefined : boxOfReference(on, reference)
    if (on !== undefined && box !== undefined) { const one = traced(book, sheet.id, on, box); found.set(one.address, one) }
  }
  return [...found.values()]
}
export interface User { readonly sheet: SheetId; readonly at: SpotKeys }
export function* usersOf(book: WorkbookReader, waiting: WaitingCells, sheet: SheetReader, { row, column }: SpotKeys): Slow<readonly User[]> {
  if (row === undefined || column === undefined) return []
  return (yield* waiting.usersOf(book, sheet.id, row, column)).map(({ sheet: on, cell }) => ({ sheet: on, at: keysOfNumber(cell) }))
}
export function tracedUsers(book: WorkbookReader, from: SheetId, users: readonly User[]): readonly Traced[] {
  return users.flatMap(({ sheet, at }) => {
    const on = book.sheet(sheet), spot = on === undefined ? undefined : spotOfKeys(on, at)
    return on === undefined || spot === undefined ? [] : [traced(book, from, on, { fromRow: spot.row, toRow: spot.row, fromColumn: spot.column, toColumn: spot.column })]
  }).sort((a, b) => (a.sheet !== b.sheet && (a.sheet === from || b.sheet === from) ? (a.sheet === from ? -1 : 1) : a.box.fromRow === b.box.fromRow ? a.box.fromColumn - b.box.fromColumn : a.box.fromRow - b.box.fromRow))
}

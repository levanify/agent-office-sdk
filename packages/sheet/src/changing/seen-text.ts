import { Result, Schema } from 'effect'
import { readAs } from '@office/core'
import { loadFormula, writeFormula } from '../calculator/formula-text.ts'
import { columnLetters, writeBox } from '../model/address.ts'
import { boxIn } from '../model/boxes.ts'
import { Area, shownValue, StoredFormula, type Cell } from '../model/cell.ts'
import { ColumnKey, RowKey } from '../model/ids.ts'
import type { LineSize } from '../model/sheet-parts.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'

const notSeen: ReadonlySet<string> = new Set([
  'id',
  'part',
  'from',
  'ours',
  'priority',
  'kept',
  'chart',
  'overlay',
  'fromFile',
  'random',
  'zone',
  'drawings',
])
const inNoOrder: ReadonlySet<string> = new Set(['notes', 'merges', 'links'])
const rowNames: ReadonlySet<string> = new Set(['row', 'rowBreaks']),
  columnNames: ReadonlySet<string> = new Set(['column', 'columnBreaks']),
  widthNames: ReadonlySet<string> = new Set(['standardWidth', 'size'])
function seen(book: WorkbookReader, sheet: SheetReader, value: unknown, name = ''): unknown {
  if (Array.isArray(value)) {
    const all = value.map((v) => seen(book, sheet, v, name))
    return inNoOrder.has(name) ? all.map((n) => JSON.stringify(n)).sort() : all
  }
  if (typeof value === 'number' && rowNames.has(name))
    return sheet.rows.positionOf(Schema.decodeUnknownSync(RowKey)(value))
  if (typeof value === 'number' && columnNames.has(name))
    return sheet.columns.positionOf(Schema.decodeUnknownSync(ColumnKey)(value))
  if (typeof value === 'number' && widthNames.has(name)) return Math.round(value * 100) / 100
  if (typeof value === 'string' && (name === 'sheet' || name === 'source'))
    return book.sheets.find((s) => s.id === value)?.name ?? value
  if (typeof value !== 'object' || value === null) return value
  const area = readAs(Area, value),
    formula = readAs(StoredFormula, value)
  if (Result.isSuccess(area)) {
    const box = boxIn(sheet, area.success)
    return box === undefined ? 'gone' : writeBox(box)
  }
  if (Result.isSuccess(formula)) return writeFormula(loadFormula(formula.success), { book, sheet })
  return Object.fromEntries(
    [...new Map<string, unknown>(Object.entries(value))]
      .filter(([key, v]) => v !== undefined && (name === 'anchor' || !notSeen.has(key)))
      .sort(([a], [b]) => (a < b ? -1 : 1))
      .map(([key, v]) => [key, seen(book, sheet, v, key)]),
  )
}
export type Looks = 'with looks' | 'without looks'
const cellSeen = (book: WorkbookReader, sheet: SheetReader, cell: Cell, looks: Looks): unknown => ({
  value: shownValue(cell),
  rich: cell.rich,
  formula: cell.formula === undefined ? undefined : writeFormula(cell.formula, { book, sheet }),
  area: cell.formula?.area === undefined ? undefined : seen(book, sheet, cell.formula.area),
  style: looks === 'without looks' ? undefined : seen(book, sheet, book.style(cell.style)),
})
const sizeSeen = (book: WorkbookReader, sheet: SheetReader, { style, ...size }: LineSize, usual?: number): unknown =>
  seen(book, sheet, { ...size, size: size.size ?? usual, style: style === undefined ? undefined : book.style(style) })
const sheetSeen = (book: WorkbookReader, sheet: SheetReader, looks: Looks): unknown => ({
  name: sheet.name,
  visibility: sheet.visibility,
  parts: seen(book, sheet, sheet.parts),
  cells: Object.fromEntries(
    [...sheet.filledRows]
      .flatMap(([row, line]) =>
        [...line]
          .filter(([, cell]) => looks === 'with looks' || cell.formula !== undefined || shownValue(cell) !== null)
          .map(([column, cell]) => ({
            row: sheet.rows.positionOf(row) ?? 0,
            column: sheet.columns.positionOf(column) ?? 0,
            cell,
          })),
      )
      .sort((a, b) => (a.row === b.row ? a.column - b.column : a.row - b.row))
      .map((c) => [`${columnLetters(c.column)}${c.row}`, cellSeen(book, sheet, c.cell, looks)]),
  ),
  rows:
    looks === 'without looks'
      ? {}
      : Object.fromEntries(
          [...sheet.rowSizes].map(([row, size]) => [String(sheet.rows.positionOf(row)), sizeSeen(book, sheet, size)]),
        ),
  columns:
    looks === 'without looks'
      ? {}
      : Object.fromEntries(
          [...sheet.columnSizes].map(([column, size]) => [
            String(sheet.columns.positionOf(column)),
            sizeSeen(book, sheet, size, sheet.parts.standardWidth),
          ]),
        ),
})
export function seenText(book: WorkbookReader, looks: Looks = 'with looks'): string {
  const [first] = book.sheets
  return JSON.stringify(
    {
      sheets: book.sheets.map((s) => sheetSeen(book, s, looks)),
      names: first === undefined ? [] : seen(book, first, book.names),
      calculation: first === undefined ? {} : seen(book, first, book.calculation),
    },
    undefined,
    1,
  )
}

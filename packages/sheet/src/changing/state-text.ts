import { storeFormula } from '../calculator/formula-text.ts'
import type { Cell } from '../model/cell.ts'
import type { LineSize } from '../model/sheet-parts.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'

const cellText = (book: WorkbookReader, { typed, rich, formula, result, spilledFrom, style }: Cell): unknown => ({ typed, rich, formula: formula === undefined ? undefined : storeFormula(formula), result, spilledFrom, style: book.style(style) })
const sizeText = (book: WorkbookReader, { style, ...size }: LineSize): unknown => ({ ...size, style: style === undefined ? undefined : book.style(style) })
const byKey = (a: readonly [number, unknown], b: readonly [number, unknown]): number => a[0] - b[0]
const sheetText = (book: WorkbookReader, sheet: SheetReader): unknown => ({
  id: sheet.id, name: sheet.name, visibility: sheet.visibility, parts: sheet.parts, rows: sheet.rows.runs, columns: sheet.columns.runs,
  rowSizes: [...sheet.rowSizes].sort(byKey).map(([key, size]) => [key, sizeText(book, size)]), columnSizes: [...sheet.columnSizes].sort(byKey).map(([key, size]) => [key, sizeText(book, size)]),
  cells: [...sheet.filledRows].sort(byKey).map(([row, line]) => [row, [...line].sort(byKey).map(([column, cell]) => [column, cellText(book, cell)])]),
})
const sorted = (value: unknown): unknown => {
  if (Array.isArray(value)) return value.map(sorted)
  if (typeof value !== 'object' || value === null) return value
  return Object.fromEntries([...new Map<string, unknown>(Object.entries(value))].sort(([a], [b]) => (a < b ? -1 : 1)).map(([key, inside]) => [key, sorted(inside)]))
}
export const stateText = (book: WorkbookReader): string => JSON.stringify(sorted({
  title: book.title, sheets: book.sheets.map((s) => sheetText(book, s)), names: book.names, calculation: book.calculation, outside: book.outside, comments: book.margin.comments, links: book.margin.links, sources: book.margin.sources,
}))

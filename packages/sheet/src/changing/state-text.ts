import { storeFormula } from '../calculator/formula-text.ts'
import type { Cell } from '../model/cell.ts'
import type { LineSize } from '../model/sheet-parts.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'

type Results = 'exact' | 'trusted' | 'none'
const resultText = (result: Cell['result'], results: Results): unknown => (results === 'none' ? undefined : results === 'trusted' && result !== undefined && result.state !== 'calculated' && result.state !== 'saved' ? 'doubtful' : result)
const cellText = (results: Results, book: WorkbookReader, { typed, rich, formula, result, spilledFrom, style }: Cell): unknown => ({ typed, rich, formula: formula === undefined ? undefined : storeFormula(formula), result: resultText(result, results), spilledFrom, style: book.style(style) })
const sizeText = (book: WorkbookReader, { style, ...size }: LineSize): unknown => ({ ...size, style: style === undefined ? undefined : book.style(style) })
const byKey = (a: readonly [number, unknown], b: readonly [number, unknown]): number => a[0] - b[0]
const byCell = (one: SheetReader['parts']['notes'][number], other: SheetReader['parts']['notes'][number]): number => (one.row === other.row ? one.column - other.column : one.row - other.row)
const sheetText = (results: Results, book: WorkbookReader, sheet: SheetReader): unknown => ({
  id: sheet.id, name: sheet.name, visibility: sheet.visibility, parts: { ...sheet.parts, notes: [...sheet.parts.notes].sort(byCell) }, rows: sheet.rows.runs, columns: sheet.columns.runs,
  rowSizes: [...sheet.rowSizes].sort(byKey).map(([key, size]) => [key, sizeText(book, size)]), columnSizes: [...sheet.columnSizes].sort(byKey).map(([key, size]) => [key, sizeText(book, size)]),
  cells: [...sheet.filledRows].sort(byKey).map(([row, line]) => [row, [...line].sort(byKey).map(([column, cell]) => [column, cellText(results, book, cell)])]),
})
const sorted = (value: unknown): unknown => {
  if (Array.isArray(value)) return value.map(sorted)
  if (typeof value !== 'object' || value === null) return value
  return Object.fromEntries([...new Map<string, unknown>(Object.entries(value))].sort(([a], [b]) => (a < b ? -1 : 1)).map(([key, inside]) => [key, sorted(inside)]))
}
export const stateText = (book: WorkbookReader, results: Results = 'exact'): string => JSON.stringify(sorted({
  title: book.title, sheets: book.sheets.map((s) => sheetText(results, book, s)), names: book.names, calculation: book.calculation, outside: book.outside, comments: book.margin.comments, links: book.margin.links, sources: book.margin.sources,
}))

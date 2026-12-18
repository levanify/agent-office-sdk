import { shownValue, type Cell, type Result } from './cell.ts'
import type { ColumnKey, RowKey } from './ids.ts'
import type { SheetReader, WorkbookReader } from './workbook.ts'

const currency = 'usd|eur|gbp|jpy|cny|chf|sek|nok|dkk|aud|cad|nzd|sgd|hkd|twd|krw|inr|idr|myr|thb|vnd|brl|mxn|zar|pln|czk|huf|ron|ils|aed|sar'
const unit = new RegExp(String.raw`(\b(in|${currency})|us\$|[$€£¥])\s*((${currency}) |\$|€|£|¥)?\s*(thousands?|millions?|billions?|mn|mm|bn|m|k)\b|\b(thousands|millions|billions)\b|(?<!\d\s?)(%|\b(bps|bp|per cent|percent)\b)|\b(${currency})\b|\((k|m|mm|mn|bn)\)`, 'i')
export const namesUnit = (text: unknown): text is string => typeof text === 'string' && unit.test(text)
export type RowKind = 'blank' | 'label' | 'heading' | 'body'
export interface Block { readonly top: number; readonly headings: number; readonly bottom: number }
export interface SheetLayout { readonly blocks: readonly Block[]; readonly labels: readonly number[]; readonly kinds: ReadonlyMap<number, RowKind>; readonly end: number }

const dateFormat = (code: string): boolean => /[ymd]/i.test(code.replace(/"[^"]*"|\[[^\][]*\]|\\./g, '')) && !/general/i.test(code)
const yearLike = (value: number): boolean => Number.isInteger(value) && value >= 1900 && value <= 2100
export function headingLike(book: WorkbookReader, cell: Cell): 'text' | 'year' | 'date' | 'number' {
  const value = shownValue(cell)
  if (typeof value === 'string') return 'text'
  if (typeof value !== 'number') return cell.formula === undefined ? 'text' : 'number'
  return dateFormat(book.style(cell.style).numberFormat) ? 'date' : yearLike(value) ? 'year' : 'number'
}
function kindOf(book: WorkbookReader, cells: readonly (readonly [number, Cell])[]): RowKind {
  const filled = cells.filter(([, cell]) => cell.formula !== undefined || cell.typed !== null || cell.spilledFrom !== undefined).sort(([a], [b]) => a - b)
  if (filled.length === 0) return 'blank'
  const likes = filled.map(([, cell]) => headingLike(book, cell)), years = filled.flatMap(([, cell], i) => (likes[i] === 'year' ? [Number(shownValue(cell))] : []))
  if (likes.includes('number') || years.length === 1 && !likes.includes('date') || years.some((y, i) => i > 0 && Math.abs(y - (years[i - 1] ?? y)) > 1)) return 'body'
  return filled.length === 1 && likes[0] === 'text' ? 'label' : 'heading'
}
const kindAt = (book: WorkbookReader, sheet: SheetReader, row: RowKey): RowKind => kindOf(book, [...(sheet.cellsIn(row) ?? [])].map(([column, cell]) => [sheet.columns.positionOf(column) ?? 0, cell]))
const headingRows = (sheet: SheetReader): readonly RowKey[] => sheet.parts.tables.flatMap(({ area, headings }) => (headings ? [area.fromRow] : []))
function firstWhere<T>(sorted: readonly T[], isPast: (one: T) => boolean): T | undefined {
  let from = 0, to = sorted.length
  while (from < to) { const middle = from + to >> 1, one = sorted[middle]; if (one !== undefined && isPast(one)) to = middle; else from = middle + 1 }
  return sorted[from]
}
function blockIn(blocks: readonly Block[], row: number): Block | undefined { const next = firstWhere(blocks, (b) => b.bottom >= row); return next !== undefined && next.top <= row ? next : undefined }
function blocksFrom(kinds: ReadonlyMap<number, RowKind>): SheetLayout {
  const rows = [...kinds].filter(([, kind]) => kind !== 'blank').sort(([a], [b]) => a - b), blocks: Block[] = []
  let open: Block | undefined
  for (const [at, kind] of rows) {
    if (kind === 'heading') {
      if (open !== undefined && open.bottom === open.headings && at === open.headings + 1) open = { top: open.top, headings: at, bottom: at }
      else { if (open !== undefined) blocks.push(open); open = { top: at, headings: at, bottom: at } }
    } else if (kind === 'body') { if (open === undefined) open = { top: at, headings: at - 1, bottom: at }; else open = { ...open, bottom: at } }
  }
  if (open !== undefined) blocks.push(open)
  return { blocks, kinds, labels: rows.filter(([at, kind]) => kind === 'label' && blockIn(blocks, at) === undefined).map(([at]) => at), end: Math.max(0, ...rows.slice(-1).map(([at, kind]) => (kind === 'label' ? at : at + 1))) }
}
function allKinds(book: WorkbookReader, sheet: SheetReader): Map<number, RowKind> {
  const kinds = new Map<number, RowKind>()
  for (const row of sheet.filledRows.keys()) { const at = sheet.rows.positionOf(row); if (at !== undefined) kinds.set(at, kindAt(book, sheet, row)) }
  for (const row of headingRows(sheet)) { const at = sheet.rows.positionOf(row); if (at !== undefined) kinds.set(at, 'heading') }
  return kinds
}
export const layoutOf = (book: WorkbookReader, sheet: SheetReader): SheetLayout => blocksFrom(allKinds(book, sheet))
export function layoutBefore(book: WorkbookReader, sheet: SheetReader, now: SheetLayout, were: ReadonlyMap<RowKey, ReadonlyMap<ColumnKey, Result | undefined>>): SheetLayout {
  const kinds = new Map(now.kinds), headings = new Set(headingRows(sheet))
  for (const [row, results] of were) {
    const at = sheet.rows.positionOf(row)
    if (at !== undefined && !headings.has(row)) kinds.set(at, kindOf(book, [...(sheet.cellsIn(row) ?? [])].map(([column, cell]) => [sheet.columns.positionOf(column) ?? 0, results.has(column) ? { ...cell, result: results.get(column) } : cell])))
  }
  return blocksFrom(kinds)
}
export class KeptLayout {
  readonly #kinds: Map<number, RowKind>
  readonly #stale = new Set<RowKey>()
  #layout: SheetLayout
  constructor(book: WorkbookReader, sheet: SheetReader) { this.#kinds = allKinds(book, sheet); this.#layout = blocksFrom(this.#kinds) }
  readonly changed = (row: RowKey): void => { this.#stale.add(row) }
  readonly now = (book: WorkbookReader, sheet: SheetReader): SheetLayout => {
    const headings = new Set(this.#stale.size === 0 ? [] : headingRows(sheet))
    let same = true
    for (const row of this.#stale) {
      const at = sheet.rows.positionOf(row), kind = headings.has(row) ? 'heading' : kindAt(book, sheet, row)
      if (at === undefined || (this.#kinds.get(at) ?? 'blank') === kind) continue
      this.#kinds.set(at, kind)
      same = false
    }
    this.#stale.clear()
    if (!same) this.#layout = blocksFrom(this.#kinds)
    return this.#layout
  }
}
export const layoutIn = (book: WorkbookReader, sheet: SheetReader): SheetLayout => book.layoutOf?.(sheet) ?? layoutOf(book, sheet)
export const blockAt = (layout: SheetLayout, row: number): Block | undefined => blockIn(layout.blocks, row)
export const reach = (block: Block): number => block.bottom + 1
export function coveredBy(layout: SheetLayout, row: number): { readonly from: number; readonly to: number } {
  const own = blockAt(layout, row)
  if (own !== undefined) return { from: own.top, to: reach(own) }
  const first = firstWhere(layout.blocks, (b) => b.top > row), next = first === undefined ? undefined : firstWhere(layout.labels, (label) => label > first.bottom)
  return { from: row, to: next === undefined ? Math.max(row, layout.end) + 1 : next - 1 }
}
export function headingsAbove(sheet: SheetReader, layout: SheetLayout, row: number, column: number): readonly string[] {
  const block = blockAt(layout, row), key = sheet.columns.keyAt(column)
  if (block === undefined || key === undefined || row <= block.headings) return []
  return Array.from({ length: block.headings - block.top + 1 }, (_, i) => block.top + i).flatMap((at) => {
    const rowKey = sheet.rows.keyAt(at), cell = rowKey === undefined ? undefined : sheet.cell(rowKey, key), value = cell === undefined ? null : shownValue(cell)
    return value === null || typeof value === 'object' ? [] : [String(value)]
  })
}
export function labelOf(sheet: SheetReader, row: number): string | undefined {
  const key = sheet.rows.keyAt(row), line = key === undefined ? undefined : sheet.cellsIn(key)
  let first: { readonly at: number; readonly text: string } | undefined
  for (const [column, cell] of line ?? []) {
    const value = shownValue(cell), at = sheet.columns.positionOf(column)
    if (typeof value === 'string' && value.trim() !== '' && at !== undefined && (first === undefined || at < first.at)) first = { at, text: value }
  }
  return first?.text
}
export function isRemark(sheet: SheetReader, layout: SheetLayout, row: number, column: number): boolean {
  const key = sheet.rows.keyAt(row)
  if (key === undefined || layout.kinds.get(row) !== 'body') return false
  const numbers = [...(sheet.cellsIn(key) ?? [])].flatMap(([at, cell]) => (typeof shownValue(cell) === 'number' ? [sheet.columns.positionOf(at) ?? 0] : []))
  return numbers.some((at) => at < column) && !numbers.some((at) => at > column)
}
interface Units { readonly table: readonly string[]; readonly line: readonly string[] }
function unitsIn(sheet: SheetReader, layout: SheetLayout, row: number): Units {
  const key = sheet.rows.keyAt(row), cells = key === undefined ? undefined : sheet.cellsIn(key), table: string[] = [], line: string[] = []
  for (const [column, cell] of cells ?? []) { const value = shownValue(cell); if (namesUnit(value)) (isRemark(sheet, layout, row, sheet.columns.positionOf(column) ?? 0) ? line : table).push(value) }
  return { table, line }
}
export const rowsWithUnits = (sheet: SheetReader, layout: SheetLayout): readonly number[] => [...layout.kinds.keys()].filter((at) => { const { table, line } = unitsIn(sheet, layout, at); return table.length + line.length > 0 })
export function unitsOver(sheet: SheetReader, layout: SheetLayout, rows: { readonly fromRow: number; readonly toRow: number }, among: Iterable<number> = layout.kinds.keys()): readonly string[] {
  const lastFor = (row: number): number => { const block = blockAt(layout, row); return block === undefined ? row : reach(block) }, last = lastFor(rows.toRow)
  return [...among].flatMap((at) => {
    if (at > last || (layout.kinds.get(at) ?? 'blank') === 'blank') return []
    const cover = coveredBy(layout, at), from = Math.max(rows.fromRow, cover.from), to = Math.min(rows.toRow, cover.to), covers = from <= to && at <= lastFor(to), isHere = at >= rows.fromRow && at <= rows.toRow
    if (!covers && !isHere) return []
    const { table, line } = unitsIn(sheet, layout, at)
    return [...(covers ? table : []), ...(isHere ? line : [])]
  })
}

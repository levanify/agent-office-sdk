import { addAll, largest } from './extremes.ts'
import { shownValue, type Cell, type Result } from './cell.ts'
import type { ColumnKey, RowKey } from './ids.ts'
import type { SheetReader, WorkbookReader } from './workbook.ts'

const currency =
  'usd|eur|gbp|jpy|cny|chf|sek|nok|dkk|aud|cad|nzd|sgd|hkd|twd|krw|inr|idr|myr|thb|vnd|brl|mxn|zar|pln|czk|huf|ron|ils|aed|sar'
const unit = new RegExp(
  String.raw`(\b(in|${currency})|us\$|[$€£¥])\s*((${currency}) |\$|€|£|¥)?\s*(thousands?|millions?|billions?|mn|mm|bn|m|k)\b|\b(thousands|millions|billions)\b|(?<!\d\s?)(%|\b(bps|bp|per cent|percent)\b)|\b(${currency})\b|\((k|m|mm|mn|bn)\)`,
  'i',
)
export const namesUnit = (text: string): boolean => unit.test(text)
export type RowKind = 'blank' | 'label' | 'heading' | 'body'
export interface Block {
  readonly top: number
  readonly headings: number
  readonly bottom: number
}
interface Units {
  readonly table: readonly string[]
  readonly line: readonly string[]
}
export interface SheetLayout {
  readonly blocks: readonly Block[]
  readonly labels: readonly number[]
  readonly kinds: ReadonlyMap<number, RowKind>
  readonly units: ReadonlyMap<number, Units>
  readonly end: number
}

const dateFormat = (code: string): boolean =>
  /[ymd]/i.test(code.replace(/"[^"]*"|\[[^\][]*\]|\\./g, '')) && !/general/i.test(code)
const yearLike = (value: number): boolean => Number.isInteger(value) && value >= 1900 && value <= 2100
export function headingLike(book: WorkbookReader, cell: Cell): 'text' | 'year' | 'date' | 'number' {
  const value = shownValue(cell)
  if (typeof value === 'string') return 'text'
  if (typeof value !== 'number') return cell.formula === undefined ? 'text' : 'number'
  return dateFormat(book.style(cell.style).numberFormat) ? 'date' : yearLike(value) ? 'year' : 'number'
}
function kindOf(book: WorkbookReader, sheet: SheetReader, cells: Iterable<readonly [ColumnKey, Cell]>): RowKind {
  const years: { readonly at: number; readonly year: number }[] = []
  let filled = 0,
    texts = 0,
    hasDate = false
  for (const [column, cell] of cells) {
    if (cell.formula === undefined && cell.typed === null && cell.spilledFrom === undefined) continue
    filled++
    const like = headingLike(book, cell)
    if (like === 'number') return 'body'
    if (like === 'text') texts++
    if (like === 'date') hasDate = true
    if (like === 'year') years.push({ at: sheet.columns.positionOf(column) ?? 0, year: Number(shownValue(cell)) })
  }
  if (filled === 0) return 'blank'
  years.sort((a, b) => a.at - b.at)
  if (
    (years.length === 1 && !hasDate) ||
    years.some(({ year }, i) => i > 0 && Math.abs(year - (years[i - 1]?.year ?? year)) > 1)
  )
    return 'body'
  return filled === 1 && texts === 1 ? 'label' : 'heading'
}
const kindAt = (book: WorkbookReader, sheet: SheetReader, row: RowKey): RowKind =>
  kindOf(book, sheet, sheet.cellsIn(row) ?? [])
const headingRows = (sheet: SheetReader): readonly RowKey[] =>
  sheet.parts.tables.flatMap(({ area, headings }) => (headings ? [area.fromRow] : []))
function firstWhere<T>(sorted: readonly T[], isPast: (one: T) => boolean): T | undefined {
  let from = 0,
    to = sorted.length
  while (from < to) {
    const middle = (from + to) >> 1,
      one = sorted[middle]
    if (one !== undefined && isPast(one)) to = middle
    else from = middle + 1
  }
  return sorted[from]
}
function blockIn(blocks: readonly Block[], row: number): Block | undefined {
  const next = firstWhere(blocks, (b) => b.bottom >= row)
  return next !== undefined && next.top <= row ? next : undefined
}
const inOrder = (units: ReadonlyMap<number, Units>): ReadonlyMap<number, Units> =>
  new Map([...units].sort(([a], [b]) => a - b))
function blocksFrom(kinds: ReadonlyMap<number, RowKind>, units: ReadonlyMap<number, Units>): SheetLayout {
  const rows = [...kinds].filter(([, kind]) => kind !== 'blank').sort(([a], [b]) => a - b),
    blocks: Block[] = []
  let open: Block | undefined
  for (const [at, kind] of rows) {
    if (kind === 'heading') {
      if (open !== undefined && open.bottom === open.headings && at === open.headings + 1)
        open = { top: open.top, headings: at, bottom: at }
      else {
        if (open !== undefined) blocks.push(open)
        open = { top: at, headings: at, bottom: at }
      }
    } else if (kind === 'body') {
      if (open === undefined) open = { top: at, headings: at - 1, bottom: at }
      else open = { ...open, bottom: at }
    }
  }
  if (open !== undefined) blocks.push(open)
  return {
    blocks,
    kinds,
    units,
    labels: rows.filter(([at, kind]) => kind === 'label' && blockIn(blocks, at) === undefined).map(([at]) => at),
    end: largest(
      rows.slice(-1).map(([at, kind]) => (kind === 'label' ? at : at + 1)),
      0,
    ),
  }
}
function allKinds(book: WorkbookReader, sheet: SheetReader): Map<number, RowKind> {
  const kinds = new Map<number, RowKind>()
  for (const row of sheet.filledRows.keys()) {
    const at = sheet.rows.positionOf(row)
    if (at !== undefined) kinds.set(at, kindAt(book, sheet, row))
  }
  for (const row of headingRows(sheet)) {
    const at = sheet.rows.positionOf(row)
    if (at !== undefined) kinds.set(at, 'heading')
  }
  return kinds
}
function hasText(cells: ReadonlyMap<ColumnKey, Cell>): boolean {
  for (const cell of cells.values()) if (typeof shownValue(cell) === 'string') return true
  return false
}
function unitsIn(sheet: SheetReader, row: RowKey, kind: RowKind): Units | undefined {
  const cells = sheet.cellsIn(row)
  if (cells === undefined || !hasText(cells)) return undefined
  const table: string[] = [],
    line: string[] = []
  for (const [column, cell] of cells) {
    const value = shownValue(cell)
    if (typeof value === 'string' && namesUnit(value))
      (kind === 'body' && standsAfterNumbers(sheet, row, sheet.columns.positionOf(column) ?? 0) ? line : table).push(
        value,
      )
  }
  return table.length + line.length === 0 ? undefined : { table, line }
}
function allUnits(sheet: SheetReader, kinds: ReadonlyMap<number, RowKind>): Map<number, Units> {
  const found = new Map<number, Units>()
  for (const row of sheet.filledRows.keys()) {
    const at = sheet.rows.positionOf(row),
      units = at === undefined ? undefined : unitsIn(sheet, row, kinds.get(at) ?? 'blank')
    if (at !== undefined && units !== undefined) found.set(at, units)
  }
  return found
}
export function layoutOf(book: WorkbookReader, sheet: SheetReader): SheetLayout {
  const kinds = allKinds(book, sheet)
  return blocksFrom(kinds, inOrder(allUnits(sheet, kinds)))
}
export function layoutBefore(
  book: WorkbookReader,
  sheet: SheetReader,
  now: SheetLayout,
  were: ReadonlyMap<RowKey, ReadonlyMap<ColumnKey, Result | undefined>>,
): SheetLayout {
  const kinds = new Map(now.kinds),
    headings = new Set(headingRows(sheet))
  for (const [row, results] of were) {
    const at = sheet.rows.positionOf(row)
    if (at !== undefined && !headings.has(row))
      kinds.set(
        at,
        kindOf(
          book,
          sheet,
          [...(sheet.cellsIn(row) ?? [])].map(([column, cell]) => [
            column,
            results.has(column) ? { ...cell, result: results.get(column) } : cell,
          ]),
        ),
      )
  }
  return blocksFrom(kinds, now.units)
}
export class KeptLayout {
  readonly #kinds: Map<number, RowKind>
  readonly #units: Map<number, Units>
  readonly #stale = new Set<RowKey>()
  #layout: SheetLayout
  constructor(book: WorkbookReader, sheet: SheetReader) {
    this.#kinds = allKinds(book, sheet)
    this.#units = allUnits(sheet, this.#kinds)
    this.#layout = blocksFrom(this.#kinds, inOrder(this.#units))
  }
  readonly changed = (row: RowKey): void => {
    this.#stale.add(row)
  }
  readonly now = (book: WorkbookReader, sheet: SheetReader): SheetLayout => {
    const headings = new Set(this.#stale.size === 0 ? [] : headingRows(sheet))
    let same = true,
      sameUnits = true
    for (const row of this.#stale) {
      const at = sheet.rows.positionOf(row),
        kind = headings.has(row) ? 'heading' : kindAt(book, sheet, row)
      if (at === undefined) continue
      const units = unitsIn(sheet, row, kind)
      if (units !== undefined || this.#units.has(at)) {
        if (units === undefined) this.#units.delete(at)
        else this.#units.set(at, units)
        sameUnits = false
      }
      if ((this.#kinds.get(at) ?? 'blank') === kind) continue
      this.#kinds.set(at, kind)
      same = false
    }
    this.#stale.clear()
    if (!same || !sameUnits)
      this.#layout = blocksFrom(this.#kinds, sameUnits ? this.#layout.units : inOrder(this.#units))
    return this.#layout
  }
}
export const layoutIn = (book: WorkbookReader, sheet: SheetReader): SheetLayout =>
  book.layoutOf?.(sheet) ?? layoutOf(book, sheet)
export const blockAt = (layout: SheetLayout, row: number): Block | undefined => blockIn(layout.blocks, row)
export const reach = (block: Block): number => block.bottom + 1
export function coveredBy(layout: SheetLayout, row: number): { readonly from: number; readonly to: number } {
  const own = blockAt(layout, row)
  if (own !== undefined) return { from: own.top, to: reach(own) }
  const first = firstWhere(layout.blocks, (b) => b.top > row),
    next = first === undefined ? undefined : firstWhere(layout.labels, (label) => label > first.bottom)
  return { from: row, to: next === undefined ? Math.max(row, layout.end) + 1 : next - 1 }
}
export function headingsAbove(sheet: SheetReader, layout: SheetLayout, row: number, column: number): readonly string[] {
  const block = blockAt(layout, row),
    key = sheet.columns.keyAt(column)
  if (block === undefined || key === undefined || row <= block.headings) return []
  return Array.from({ length: block.headings - block.top + 1 }, (_, i) => block.top + i).flatMap((at) => {
    const rowKey = sheet.rows.keyAt(at),
      cell = rowKey === undefined ? undefined : sheet.cell(rowKey, key),
      value = cell === undefined ? null : shownValue(cell)
    return value === null || typeof value === 'object' ? [] : [String(value)]
  })
}
export interface Label {
  readonly at: number
  readonly text: string
}
export const labelOf = (sheet: SheetReader, row: number, besides?: number): string | undefined =>
  labelIn(sheet, row, besides)?.text
export function labelIn(sheet: SheetReader, row: number, besides?: number): Label | undefined {
  const key = sheet.rows.keyAt(row),
    line = key === undefined ? undefined : sheet.cellsIn(key)
  let first: Label | undefined
  for (const column of line?.keys() ?? []) {
    const at = sheet.columns.positionOf(column)
    if (at === undefined || at === besides || (first !== undefined && at > first.at)) continue
    const value = shownValue(line?.get(column))
    if (typeof value === 'string' && value.trim() !== '') first = { at, text: value }
  }
  return first
}
function standsAfterNumbers(sheet: SheetReader, row: RowKey, column: number): boolean {
  const numbers = [...(sheet.cellsIn(row) ?? [])].flatMap(([at, cell]) =>
    typeof shownValue(cell) === 'number' ? [sheet.columns.positionOf(at) ?? 0] : [],
  )
  return numbers.some((at) => at < column) && !numbers.some((at) => at > column)
}
export function isRemark(sheet: SheetReader, layout: SheetLayout, row: number, column: number): boolean {
  const key = sheet.rows.keyAt(row)
  return key !== undefined && layout.kinds.get(row) === 'body' && standsAfterNumbers(sheet, key, column)
}
interface Rows {
  readonly fromRow: number
  readonly toRow: number
}
export function unitsOver(layout: SheetLayout, { fromRow, toRow }: Rows): readonly string[] {
  const lastFor = (row: number): number => {
      const block = blockAt(layout, row)
      return block === undefined ? row : reach(block)
    },
    last = lastFor(toRow),
    found: string[] = []
  for (const [at, { table }] of layout.units) {
    if (at > last) break
    if (table.length === 0 || (layout.kinds.get(at) ?? 'blank') === 'blank') continue
    const cover = coveredBy(layout, at),
      from = Math.max(fromRow, cover.from),
      to = Math.min(toRow, cover.to)
    if (from <= to && at <= lastFor(to)) addAll(found, table)
  }
  return found
}
export const unitsBeside = (layout: SheetLayout, { fromRow, toRow }: Rows): readonly string[] =>
  [...layout.units].flatMap(([at, { line }]) => (at >= fromRow && at <= toRow ? line : []))

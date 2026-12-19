import { Amount, trusted } from '@office/core'
import { columnPixels, digitOf } from './column-width.ts'
import type { ColumnKey, RowKey } from './ids.ts'
import { isLoose, type Anchor, type Drawing } from './sheet-parts.ts'
import type { SheetReader, WorkbookReader } from './workbook.ts'

type Corner = Anchor['from']
const amount: (n: number) => Corner['right'] = trusted(Amount)
interface Line { readonly at: number; readonly size: number }
const fileUnitsInPixel = 9_525, pointsInPixel = 0.75
const rowUnits = (points: number): number => Math.round(points / pointsInPixel) * fileUnitsInPixel
function lines<Key>(sizes: ReadonlyMap<Key, { readonly size?: number | undefined; readonly hidden: boolean }>, positionOf: (key: Key) => number | undefined, standard: number, units: (size: number) => number): readonly Line[] {
  const found: Line[] = []
  for (const [key, size] of sizes) {
    const at = positionOf(key), height = size.hidden ? 0 : size.size === undefined ? standard : units(size.size)
    if (at !== undefined && height !== standard) found.push({ at, size: height })
  }
  return found.sort((a, b) => a.at - b.at)
}
const before = (list: readonly Line[], standard: number, position: number): number => list.reduce((sum, line) => (line.at < position ? sum + line.size - standard : sum), (position - 1) * standard)
const sizeAt = (list: readonly Line[], standard: number, position: number): number => list.find((line) => line.at === position)?.size ?? standard
function find(list: readonly Line[], standard: number, offset: number): { readonly position: number; readonly rest: number } {
  let position = 1, left = Math.max(0, offset)
  for (const line of list) {
    const plain = (line.at - position) * standard
    if (left < plain) break
    left -= plain
    position = line.at
    if (left < line.size) return { position, rest: left }
    left -= line.size
    position++
  }
  const more = standard > 0 ? Math.floor(left / standard) : 0
  return { position: position + more, rest: left - more * standard }
}
export interface Point { readonly x: number; readonly y: number }
export class Grid {
  readonly #sheet: SheetReader
  readonly #rows: readonly Line[]
  readonly #columns: readonly Line[]
  readonly #height: number
  readonly #width: number
  constructor(sheet: SheetReader, digit: number) {
    const columnUnits = (shown: number): number => columnPixels(shown, digit) * fileUnitsInPixel
    this.#sheet = sheet
    this.#height = rowUnits(sheet.parts.standardHeight)
    this.#width = columnUnits(sheet.parts.standardWidth)
    this.#rows = lines<RowKey>(sheet.rowSizes, sheet.rows.positionOf, this.#height, rowUnits)
    this.#columns = lines<ColumnKey>(sheet.columnSizes, sheet.columns.positionOf, this.#width, columnUnits)
  }
  readonly pointOf = (corner: Corner, loose = false): { readonly x: number; readonly y: number } | undefined => {
    const row = this.#sheet.rows.positionOf(corner.row), column = this.#sheet.columns.positionOf(corner.column)
    return row === undefined || column === undefined ? undefined : { x: before(this.#columns, this.#width, column) + (loose ? corner.right : Math.min(corner.right, sizeAt(this.#columns, this.#width, column))), y: before(this.#rows, this.#height, row) + (loose ? corner.down : Math.min(corner.down, sizeAt(this.#rows, this.#height, row))) }
  }
  readonly looseAt = ({ x, y }: Point): Corner | undefined => {
    const row = this.#sheet.rows.keyAt(1), column = this.#sheet.columns.keyAt(1)
    return row === undefined || column === undefined ? undefined : { row, column, right: amount(Math.round(x)), down: amount(Math.round(y)) }
  }
  readonly cornerAt = ({ x, y }: { readonly x: number; readonly y: number }): Corner | undefined => {
    const down = find(this.#rows, this.#height, y), right = find(this.#columns, this.#width, x), row = this.#sheet.rows.keyAt(Math.min(down.position, this.#sheet.rows.length)), column = this.#sheet.columns.keyAt(Math.min(right.position, this.#sheet.columns.length))
    return row === undefined || column === undefined ? undefined : { row, column, right: amount(Math.round(right.rest)), down: amount(Math.round(down.rest)) }
  }
}
export function cornerUnder(book: Pick<WorkbookReader, 'style'>, sheet: SheetReader, { anchor }: Pick<Drawing, 'anchor'>): Corner {
  if (!isLoose(anchor)) return anchor.from
  const grid = new Grid(sheet, digitOf(book.style(0).font)), point = grid.pointOf(anchor.from, true)
  return (point === undefined ? undefined : grid.cornerAt(point)) ?? anchor.from
}

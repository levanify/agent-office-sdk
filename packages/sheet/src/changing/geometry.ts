import { columnPixels, digitOf } from '../model/column-width.ts'
import type { ColumnKey, RowKey, SheetId } from '../model/ids.ts'
import { isLoose, type Anchor, type Drawing } from '../model/sheet-parts.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import { amount } from './lasting.ts'
import type { Recording } from './recording.ts'

type Corner = Anchor['from']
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
class Grid {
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
export function sizeOfDrawing(book: WorkbookReader, sheet: SheetReader, { anchor }: Drawing): { readonly width: number; readonly height: number } {
  if (anchor.to === undefined) return { width: anchor.width ?? 0, height: anchor.height ?? 0 }
  const grid = new Grid(sheet, digitOf(book.style(0).font)), from = grid.pointOf(anchor.from), to = grid.pointOf(anchor.to)
  return from === undefined || to === undefined ? { width: 0, height: 0 } : { width: Math.max(0, to.x - from.x), height: Math.max(0, to.y - from.y) }
}
export function cornerUnder(book: Pick<WorkbookReader, 'style'>, sheet: SheetReader, { anchor }: Pick<Drawing, 'anchor'>): Corner {
  if (!isLoose(anchor)) return anchor.from
  const grid = new Grid(sheet, digitOf(book.style(0).font)), point = grid.pointOf(anchor.from, true)
  return (point === undefined ? undefined : grid.cornerAt(point)) ?? anchor.from
}
export function keepDrawings(to: Recording, id: SheetId, change: () => void): void {
  const sheet = to.sheet(id), { drawings } = sheet.parts
  if (drawings.length === 0) { change(); return }
  const digit = digitOf(to.book.style(0).font), old = new Grid(sheet, digit), were = drawings.map(({ anchor }) => ({ from: old.pointOf(anchor.from, isLoose(anchor)), to: anchor.to === undefined ? undefined : old.pointOf(anchor.to) }))
  change()
  const grid = new Grid(sheet, digit), now = sheet.parts.drawings, next = now.map((drawing, i) => placed(sheet, drawing, were[i]?.from, were[i]?.to, grid))
  if (next.some((d, i) => d !== now[i])) to.part(id, 'drawings', next)
}
type Point = { readonly x: number; readonly y: number }
function placed(sheet: SheetReader, drawing: Drawing, was: Point | undefined, end: Point | undefined, grid: Grid): Drawing {
  const { anchor } = drawing, loose = isLoose(anchor), from = anchor.follows === 'nothing' && was !== undefined ? cornerNear(grid, anchor.from, was, loose) : standing(sheet, anchor.from), start = grid.pointOf(from)
  const last = anchor.to === undefined ? undefined : anchor.follows === 'both' || was === undefined || end === undefined || start === undefined ? standing(sheet, anchor.to) : cornerNear(grid, anchor.to, { x: start.x + end.x - was.x, y: start.y + end.y - was.y })
  return from === anchor.from && last === anchor.to ? drawing : { ...drawing, anchor: { ...anchor, from, to: last } }
}
function cornerNear(grid: Grid, corner: Corner, wanted: Point, loose = false): Corner {
  const now = grid.pointOf(corner, loose)
  return now !== undefined && now.x === wanted.x && now.y === wanted.y ? corner : (loose ? grid.looseAt(wanted) : grid.cornerAt(wanted)) ?? corner
}
function standing(sheet: SheetReader, corner: Corner): Corner {
  const row = sheet.rows.nearest(corner.row, 'down') ?? corner.row, column = sheet.columns.nearest(corner.column, 'down') ?? corner.column
  return row === corner.row && column === corner.column ? corner : { row, column, right: column === corner.column ? corner.right : amount(0), down: row === corner.row ? corner.down : amount(0) }
}

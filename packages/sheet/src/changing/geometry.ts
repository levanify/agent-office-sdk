import { digitOf } from '../model/column-width.ts'
import type { SheetId } from '../model/ids.ts'
import { isLoose, type Anchor, type Drawing } from '../model/sheet-parts.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import { Grid, type Point } from '../model/sheet-grid.ts'
import { amount } from './lasting.ts'
import type { Recording } from './recording.ts'

type Corner = Anchor['from']
export function sizeOfDrawing(book: WorkbookReader, sheet: SheetReader, { anchor }: Drawing): { readonly width: number; readonly height: number } {
  if (anchor.to === undefined) return { width: anchor.width ?? 0, height: anchor.height ?? 0 }
  const grid = new Grid(sheet, digitOf(book.style(0).font)), from = grid.pointOf(anchor.from), to = grid.pointOf(anchor.to)
  return from === undefined || to === undefined ? { width: 0, height: 0 } : { width: Math.max(0, to.x - from.x), height: Math.max(0, to.y - from.y) }
}
export function keepDrawings(to: Recording, id: SheetId, change: () => void): void {
  const sheet = to.sheet(id), { drawings } = sheet.parts
  if (drawings.length === 0) { change(); return }
  const digit = digitOf(to.book.style(0).font), old = new Grid(sheet, digit), were = drawings.map(({ anchor }) => ({ from: old.pointOf(anchor.from, isLoose(anchor)), to: anchor.to === undefined ? undefined : old.pointOf(anchor.to) }))
  change()
  const grid = new Grid(sheet, digit), now = sheet.parts.drawings, next = now.map((drawing, i) => placed(sheet, drawing, were[i]?.from, were[i]?.to, grid))
  if (next.some((d, i) => d !== now[i])) to.part(id, 'drawings', next)
}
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

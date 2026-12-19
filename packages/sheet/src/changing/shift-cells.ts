import { shifted, areaIn, boxIn, contains, crosses, joined, meet, minus } from '../model/boxes.ts'
import type { Box } from '../model/address.ts'
import type { Area, Cell, Reference } from '../model/cell.ts'
import { mostColumns, mostRows, type ColumnKey, type RowKey, type SheetId } from '../model/ids.ts'
import type { SheetReader } from '../model/workbook.ts'
import { whenCellsMove } from './follow.ts'
import { filledIn } from './edit-parts.ts'
import { followMargin } from './follow-margin.ts'
import { followFormulas, followPlaces, followStoredFormulas, type FollowParts, type Regions } from './follow-parts.ts'
import { splitSources } from './links-go.ts'
import type { Recording } from './recording.ts'
import { columnRuns, rowRuns } from './new-keys.ts'
import type { Went } from './went.ts'

type Shape = Reference['shape']
export interface Way {
  readonly reach: Box
  readonly cell: (row: number, column: number) => { readonly row: number; readonly column: number } | 'gone' | 'same'
  readonly range: (box: Box, shape: Shape) => Box | 'gone' | undefined
  readonly whole: (box: Box) => Box | 'gone' | undefined
  readonly pieces: (box: Box) => readonly Box[]
  readonly torn: (box: Box) => readonly Box[]
  readonly areas: readonly { readonly from: Box; readonly to: Box | undefined }[]
  readonly covers?: Box | undefined
}
const uncut = (part: Box, box: Box): boolean => !crosses(part, box) || contains(part, box)
export const staysWhole = ({ areas, covers }: Way, box: Box): boolean => areas.every(({ from }) => uncut(from, box)) && (covers === undefined || uncut(covers, box) || areas.some(({ from }) => contains(from, box)))
export type Side = 'down' | 'right' | 'up' | 'left'

const turned = (box: Box): Box => ({ fromRow: box.fromColumn, toRow: box.toColumn, fromColumn: box.fromRow, toColumn: box.toRow })
const apart = (box: Box, hole: Box): readonly Box[] => { const part = meet(box, hole); return part === undefined ? [box] : [part, ...minus(box, part)] }
function across(way: Way): Way {
  const back = (box: Box | 'gone' | undefined): Box | 'gone' | undefined => (box === undefined || box === 'gone' ? box : turned(box))
  return {
    reach: turned(way.reach), range: (box, shape) => back(way.range(turned(box), shape)), whole: (box) => back(way.whole(turned(box))), pieces: (box) => way.pieces(turned(box)).map(turned), torn: (box) => way.torn(turned(box)).map(turned),
    covers: way.covers === undefined ? undefined : turned(way.covers), areas: way.areas.map(({ from, to }) => ({ from: turned(from), to: to === undefined ? undefined : turned(to) })),
    cell: (row, column) => { const at = way.cell(column, row); return typeof at === 'string' ? at : { row: at.column, column: at.row } },
  }
}
function opening(hole: Box, last: number): Way {
  const count = hole.toRow - hole.fromRow + 1, reach = { ...hole, toRow: last }, within = (box: Box): boolean => box.fromColumn >= hole.fromColumn && box.toColumn <= hole.toColumn
  const moved = (box: Box): Box => ({ ...box, fromRow: box.fromRow >= hole.fromRow ? box.fromRow + count : box.fromRow, toRow: Math.min(last, box.toRow + count) })
  return {
    areas: [...(hole.toRow < last ? [{ from: { ...reach, toRow: last - count }, to: { ...reach, fromRow: hole.fromRow + count } }] : []), { from: { ...reach, fromRow: Math.max(hole.fromRow, last - count + 1) }, to: undefined }],
    reach, torn: (box) => (within(box) ? [box] : apart(box, reach)), cell: (row, column) => (row < hole.fromRow || column < hole.fromColumn || column > hole.toColumn ? 'same' : { row: row + count, column }),
    range: (box) => (within(box) && box.toRow >= hole.fromRow ? moved(box) : undefined),
    whole: (box) => (within(box) && box.toRow >= hole.fromRow ? moved(box) : undefined),
    pieces: (box) => { if (within(box)) return box.toRow < hole.fromRow ? [box] : [moved(box)]; const part = meet(box, reach); return part === undefined ? [box] : joined([...minus(box, reach), moved(part)]) },
  }
}
function closingUp(hole: Box, last: number): Way {
  const count = hole.toRow - hole.fromRow + 1, reach = { ...hole, toRow: last }, within = (box: Box): boolean => box.fromColumn >= hole.fromColumn && box.toColumn <= hole.toColumn
  const moved = (box: Box): Box | 'gone' => {
    const next = { ...box, fromRow: box.fromRow > hole.toRow ? box.fromRow - count : Math.min(box.fromRow, hole.fromRow), toRow: box.toRow > hole.toRow ? box.toRow - count : Math.min(box.toRow, hole.fromRow - 1) }
    return next.fromRow > next.toRow ? 'gone' : next
  }
  return {
    areas: [{ from: hole, to: undefined }, ...(hole.toRow < last ? [{ from: { ...reach, fromRow: hole.toRow + 1 }, to: { ...reach, toRow: last - count } }] : [])],
    reach, torn: (box) => (within(box) ? [box] : apart(box, reach)), cell: (row, column) => (row < hole.fromRow || column < hole.fromColumn || column > hole.toColumn ? 'same' : row <= hole.toRow ? 'gone' : { row: row - count, column }),
    range: (box) => (within(box) && box.toRow >= hole.fromRow ? moved(box) : undefined),
    whole: (box) => (within(box) && box.toRow >= hole.fromRow ? moved(box) : undefined),
    pieces: (box) => { const part = within(box) ? box : meet(box, reach), next = part === undefined || part.toRow < hole.fromRow ? part : moved(part); return part === undefined ? [box] : joined([...(within(box) ? [] : minus(box, reach)), ...(next === undefined || next === 'gone' ? [] : [next])]) },
  }
}
export function shiftWay(hole: Box, side: Side): Way {
  switch (side) {
    case 'down': return opening(hole, mostRows)
    case 'right': return across(opening(turned(hole), mostColumns))
    case 'up': return closingUp(hole, mostRows)
    case 'left': return across(closingUp(turned(hole), mostColumns))
  }
}
export function moveWay(source: Box, rows: number, columns: number, elsewhere: boolean): Way {
  const target = shifted(source, rows, columns)
  const edge = (box: Box): Box | undefined => {
    const wide = source.fromColumn <= box.fromColumn && source.toColumn >= box.toColumn, tall = source.fromRow <= box.fromRow && source.toRow >= box.toRow
    if (wide && columns === 0 && !tall) return source.toRow >= box.toRow && source.fromRow > box.fromRow && source.fromRow <= box.toRow ? grown(box, { toRow: box.toRow + rows }) : source.fromRow <= box.fromRow && source.toRow < box.toRow && source.toRow >= box.fromRow ? grown(box, { fromRow: box.fromRow + rows }) : undefined
    if (tall && rows === 0 && !wide) return source.toColumn >= box.toColumn && source.fromColumn > box.fromColumn && source.fromColumn <= box.toColumn ? grown(box, { toColumn: box.toColumn + columns }) : source.fromColumn <= box.fromColumn && source.toColumn < box.toColumn && source.toColumn >= box.fromColumn ? grown(box, { fromColumn: box.fromColumn + columns }) : undefined
    return undefined
  }
  return {
    areas: [{ from: source, to: target }], covers: elsewhere ? undefined : target, torn: (box) => apart(box, source), reach: elsewhere ? source : { fromRow: Math.min(source.fromRow, target.fromRow), toRow: Math.max(source.toRow, target.toRow), fromColumn: Math.min(source.fromColumn, target.fromColumn), toColumn: Math.max(source.toColumn, target.toColumn) },
    cell: (row, column) => {
      const at = { fromRow: row, toRow: row, fromColumn: column, toColumn: column }
      return contains(source, at) ? { row: row + rows, column: column + columns } : !elsewhere && contains(target, at) ? 'gone' : 'same'
    },
    range: (box) => (contains(source, box) ? shifted(box, rows, columns) : !elsewhere && contains(target, box) ? 'gone' : elsewhere ? undefined : edge(box)),
    whole: (box) => (contains(source, box) ? shifted(box, rows, columns) : undefined),
    pieces: (box) => { const part = meet(box, source), rest = minus(box, source), left = elsewhere ? rest : rest.flatMap((piece) => minus(piece, target)); return joined([...left, ...(part === undefined || elsewhere ? [] : [shifted(part, rows, columns)])]) },
  }
}
const grown = (box: Box, change: Partial<Box>): Box | undefined => { const next = { ...box, ...change }; return next.fromRow > next.toRow || next.fromColumn > next.toColumn || next.fromRow < 1 || next.fromColumn < 1 ? undefined : next }

export interface Shifting { readonly from: SheetId; readonly to: SheetId; readonly way: Way }
interface Spot { readonly row: RowKey; readonly column: ColumnKey }
export function shiftCells(to: Recording, { from, to: onto, way }: Shifting): void {
  splitSources(to, from, way.torn)
  const sheet = to.sheet(from), target = to.sheet(onto), moves: { readonly was: Spot; readonly cell: Cell; readonly next: Spot | undefined }[] = [], covered: Spot[] = []
  const spot = (on: SheetReader, at: { readonly row: number; readonly column: number }): Spot | undefined => { const row = on.rows.keyAt(at.row), column = on.columns.keyAt(at.column); return row === undefined || column === undefined ? undefined : { row, column } }
  const landing = (row: RowKey, column: ColumnKey): Spot | 'gone' | 'same' => {
    const at = sheet.rows.positionOf(row), across = sheet.columns.positionOf(column), next = at === undefined || across === undefined ? 'same' : way.cell(at, across)
    return typeof next === 'string' ? next : spot(target, next) ?? 'gone'
  }
  for (const [row, line] of sheet.filledRows) for (const [column, cell] of line) {
    const next = landing(row, column)
    if (next === 'gone') covered.push({ row, column }); else if (next !== 'same') moves.push({ was: { row, column }, cell, next })
  }
  for (const { row, column } of [...covered, ...moves.map((m) => m.was)]) to.cell(from, row, column, undefined)
  const first = way.cell(way.reach.fromRow, way.reach.fromColumn), last = way.cell(way.reach.toRow, way.reach.toColumn)
  if (from !== onto && typeof first !== 'string' && typeof last !== 'string') for (const { row, column } of filledIn(target, { fromRow: first.row, toRow: last.row, fromColumn: first.column, toColumn: last.column })) to.cell(onto, row, column, undefined)
  for (const { cell, next } of moves) {
    if (next === undefined) continue
    const master = cell.spilledFrom === undefined ? undefined : landing(cell.spilledFrom.row, cell.spilledFrom.column)
    to.cell(onto, next.row, next.column, master === undefined ? cell : typeof master === 'string' ? { ...cell, result: undefined, spilledFrom: undefined } : { ...cell, spilledFrom: master })
  }
  const landed = new Set(moves.flatMap((m) => (m.next === undefined ? [] : [`${m.next.row}/${m.next.column}`]))), follow = whenCellsMove(sheet, target, way.range, way.reach), whole = whenCellsMove(sheet, target, way.whole, way.reach)
  const regions = (areas: readonly Area[]): Regions => {
    const boxes = areas.flatMap((area) => boxIn(sheet, area) ?? []), next = boxes.flatMap((box) => (crosses(box, way.reach) ? way.pieces(box) : [box])), [old] = boxes, [top] = next
    return { areas: next.flatMap((box) => areaIn(sheet, box) ?? []), moved: old === undefined || top === undefined ? { rows: 0, columns: 0 } : { rows: top.fromRow - old.fromRow, columns: top.fromColumn - old.fromColumn } }
  }
  const parts: FollowParts = { ...follow, before: sheet, regions, whole: (area) => (whole.concerns(area) ? whole.lands(area, 'range') : 'same'), here: (row, column) => { const next = landing(row, column); return next === 'gone' ? 'gone' : next === 'same' ? { sheet: from, row, column } : { sheet: onto, ...next } } }
  followFormulas(to, parts, from === onto ? undefined : { sheet: onto, moved: (row, column) => landed.has(`${row}/${column}`) })
  followStoredFormulas(to, parts)
  followPlaces(to, parts)
  followMargin(to, parts)
  const block = (on: SheetReader, box: Box): NonNullable<Went['parts'][number]['from']> => ({ rows: rowRuns(on.rows, [[box.fromRow, box.toRow]]), columns: columnRuns(on.columns, [[box.fromColumn, box.toColumn]]) })
  to.went({ sheet: from, onto, parts: way.areas.map((area) => ({ from: block(sheet, area.from), ...(area.to === undefined ? {} : { to: block(target, area.to) }) })) })
}

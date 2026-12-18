import { child, elementsOf, type Element } from '@office/ooxml'
import { flowing, paragraphsIn, rowsOf } from '../model/flow.ts'
import type { Edges, Line } from '../model/lines.ts'
import { allSeats, columnCount, type Seat } from '../model/table-grid.ts'
import { idOf, lengthOf, switchOf, valueOf } from '../model/tree.ts'
import type { LayoutWork } from './layout-work.ts'
import { placedDown, type CellPart, type PlacedStrip, type RowStrip, type TableRun } from './strips.ts'
import { columnWidths, TableLook, type CellLook } from './table-look.ts'

interface Laid { readonly seat: Seat; readonly look: CellLook; readonly deep: number; readonly placed: readonly PlacedStrip[]; readonly height: number }
const heavier = (a: Line | undefined, b: Line | undefined): Line | undefined => (a === undefined ? b : b === undefined || a.width >= b.width ? a : b)
export const notesIn = (placed: readonly PlacedStrip[]): readonly string[] => placed.flatMap((p) => p.strip.notes)

function deepOf(seats: readonly (readonly Seat[])[], { row, column, merge }: Seat): number {
  if (merge !== 'start') return 1
  let deep = 1
  while (seats[row + deep]?.some((s) => s.column === column && s.merge === 'goes-on') === true) deep++
  return deep
}
export function tableStrips(table: Element, room: number, work: LayoutWork): readonly RowStrip[] {
  const seats = allSeats(table), rows = rowsOf(table), count = columnCount(table), settings = child(table, 'w:tblPr'), look = new TableLook(table, { rows: rows.length, columns: count }, work), widths = columnWidths(table, count, room, seats)
  const starts = [0]
  for (const w of widths) starts.push((starts.at(-1) ?? 0) + w)
  const total = starts.at(-1) ?? 0, align = valueOf(settings, 'w:jc'), indent = lengthOf(child(settings, 'w:tblInd')?.attributes['w:w']) ?? 0
  const left = align === 'center' ? (room - total) / 2 : align === 'right' || align === 'end' ? room - total : indent - (work.rules.version >= 15 ? 0 : look.margin.left)
  const laid = new Map<string, Laid>(), heights: number[] = []
  for (const [r, row] of seats.entries()) {
    for (const seat of row) {
      if (seat.merge === 'goes-on' && r > 0) continue
      const deep = deepOf(seats, seat), own = look.cell(seat, deep), width = (starts[seat.column + seat.wide] ?? total) - (starts[seat.column] ?? 0), stack = work.stack([...flowing(elementsOf(seat.cell))], Math.max(4, width - own.margin.left - own.margin.right), { ...work, inside: own.inside, cell: true, on: own.fill ?? work.on, grid: work.rules.gridInTables ? work.grid : undefined })
      laid.set(`${r}/${seat.column}`, { seat, look: own, deep, placed: placedDown(stack.strips).placed, height: stack.height + own.margin.top + own.margin.bottom })
    }
  }
  const exact = rows.map((row) => { const h = child(child(row, 'w:trPr'), 'w:trHeight'); return { rule: h?.attributes['w:hRule'], value: lengthOf(h?.attributes['w:val']) ?? 0 } })
  for (const [r, row] of seats.entries()) {
    const line = row.reduce((most, s) => Math.max(most, laid.get(`${r}/${s.column}`)?.look.lines.top?.width ?? 0), 0), { rule, value } = exact[r] ?? { rule: undefined, value: 0 }
    const content = row.reduce((most, s) => { const own = laid.get(`${r}/${s.column}`); return own === undefined || own.deep > 1 ? most : Math.max(most, own.height) }, 0)
    heights.push(rule === 'exact' ? value : Math.max(value, content + line))
  }
  for (const { seat, deep, height } of laid.values()) {
    if (deep === 1) continue
    const last = seat.row + deep - 1, there = heights.slice(seat.row, last + 1).reduce((a, b) => a + b, 0)
    if (height > there && exact[last]?.rule !== 'exact') heights[last] = (heights[last] ?? 0) + height - there
  }
  const headers: RowStrip[] = [], block = idOf(table), run: TableRun = { block, headers, notExact: limits(settings) }, strips: RowStrip[] = []
  for (const [r, row] of seats.entries()) {
    const cells = row.map((seat) => cellPart({ seat, row: r, laid, heights, seats, x: left + (starts[seat.column] ?? 0), width: (starts[seat.column + seat.wide] ?? total) - (starts[seat.column] ?? 0) })), settingsOfRow = child(rows[r], 'w:trPr')
    const first = [...paragraphsIn(row[0] === undefined ? [] : elementsOf(row[0].cell))][0], keep = first !== undefined && work.doc.formatting.paragraph(first, laid.get(`${r}/0`)?.look.inside ?? work.inside).keepNext
    const strip: RowStrip = { kind: 'row', table: run, index: r, cells, height: heights[r] ?? 0, before: 0, glued: keep && r < seats.length - 1, notes: cells.flatMap((c) => notesIn(c.inside)), starts: false, ends: undefined, whole: switchOf(settingsOfRow, 'w:cantSplit') === true || exact[r]?.rule === 'exact' }
    if (headers.length === r && switchOf(settingsOfRow, 'w:tblHeader') === true && r < seats.length - 1) headers.push(strip)
    strips.push(strip)
  }
  return strips
}
const limits = (settings: Element | undefined): readonly string[] => [...(child(settings, 'w:tblpPr') === undefined ? [] : ['A table that floats beside text is drawn in the text']), ...(switchOf(settings, 'w:bidiVisual') === true ? ['A table that runs from right to left is drawn from left to right'] : []), ...(child(settings, 'w:tblCellSpacing') === undefined ? [] : ['Space between the cells of a table is not drawn'])]
interface PartAsk { readonly seat: Seat; readonly row: number; readonly laid: ReadonlyMap<string, Laid>; readonly heights: readonly number[]; readonly seats: readonly (readonly Seat[])[]; readonly x: number; readonly width: number }
function cellPart({ seat, row, laid, heights, seats, x, width }: PartAsk): CellPart {
  let from = row
  while (from > 0 && !laid.has(`${from}/${seat.column}`)) from--
  const own = laid.get(`${from}/${seat.column}`), above = seats[row - 1]?.find((s) => s.column === seat.column), before = seats[row]?.find((s) => s.column + s.wide === seat.column), block = idOf(own?.seat.cell ?? seat.cell)
  if (own === undefined) return { block, column: seat.column, columns: seat.wide, x, width, fill: undefined, lines: { top: undefined, left: undefined, bottom: undefined, right: undefined }, top: 0, bottom: 0, left: 0, inside: [], joined: false }
  const { look, deep, placed, height } = own, over = heights.slice(from, row).reduce((a, b) => a + b, 0), all = heights.slice(from, from + deep).reduce((a, b) => a + b, 0), here = heights[row] ?? 0, free = Math.max(0, all - height), lead = look.lines.top?.width ?? 0
  const down = look.margin.top + (look.vertical === 'center' ? free / 2 : look.vertical === 'bottom' ? free : Math.min(lead, free)), joined = row + 1 < from + deep
  const inside = deep === 1 ? placed.map((p) => ({ ...p, y: p.y + down })) : placed.flatMap((p) => { const y = p.y + down - over; return (y >= 0 || row === from) && (y < here || !joined) ? [{ ...p, y }] : [] })
  const upper = above === undefined ? undefined : lineBelow(laid, above, row - 1), leftward = before === undefined ? undefined : laid.get(`${from}/${before.column}`)?.look.lines.right
  const lines: Edges<Line | undefined> = { top: row > from ? undefined : heavier(look.lines.top, upper), left: heavier(look.lines.left, leftward), bottom: joined ? undefined : look.lines.bottom, right: look.lines.right }
  return { block, column: seat.column, columns: seat.wide, x, width, fill: look.fill, lines, top: look.margin.top, bottom: look.margin.bottom, left: look.margin.left, inside, joined }
}
function lineBelow(laid: ReadonlyMap<string, Laid>, seat: Seat, row: number): Line | undefined {
  for (let r = row; r >= 0; r--) { const own = laid.get(`${r}/${seat.column}`); if (own !== undefined) return own.look.lines.bottom }
  return undefined
}

export function splitRow(strip: RowStrip, room: number): readonly [RowStrip, RowStrip] | undefined {
  if (strip.whole) return undefined
  const firsts: CellPart[] = [], seconds: CellPart[] = []
  let tallest = 0, left = 0
  for (const cell of strip.cells) {
    let cut = cell.inside.findIndex((p) => p.y + p.strip.height + cell.bottom > room + 0.01)
    if (cut < 0) cut = cell.inside.length
    while (cut > 0 && cut < cell.inside.length && cell.inside[cut - 1]?.strip.glued === true) cut--
    const over = cell.inside[cut], parts = over?.strip.kind === 'row' && over.strip.index >= over.strip.table.headers.length ? splitRow(over.strip, room - over.y - cell.bottom) : undefined
    if (cut === 0 && cell.inside.length > 0 && parts === undefined) return undefined
    const first = [...cell.inside.slice(0, cut), ...(over === undefined || parts === undefined ? [] : [{ ...over, strip: parts[0] }])], rest = over === undefined || parts === undefined ? cell.inside.slice(cut) : [{ ...over, strip: parts[1] }, ...cell.inside.slice(cut + 1).map((p) => ({ ...p, y: p.y + parts[1].height - over.strip.height }))], start = rest[0]?.y ?? 0, end = first.at(-1), last = rest.at(-1)
    firsts.push({ ...cell, inside: first, lines: { ...cell.lines, bottom: cell.lines.bottom ?? cell.lines.top }, joined: cell.joined })
    seconds.push({ ...cell, inside: rest.map((p) => ({ ...p, y: p.y - start + cell.top })) })
    tallest = Math.max(tallest, end === undefined ? 0 : end.y + end.strip.height + cell.bottom)
    left = Math.max(left, last === undefined ? 0 : last.y - start + cell.top + last.strip.height + cell.bottom)
  }
  if (left === 0) return undefined
  const make = (cells: readonly CellPart[], height: number): RowStrip => ({ ...strip, cells, height, notes: cells.flatMap((c) => notesIn(c.inside)), glued: false })
  return [make(firsts, Math.min(room, Math.max(tallest, 0))), make(seconds, left)]
}

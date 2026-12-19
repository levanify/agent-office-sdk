import { isRefusal, refuse, type Refusal } from '@office/core'
import { rectangle, type FontBook, type Further, type GridCell, type GridLine, type Instruction, type SeenSheet, type Turns } from '@office/draw'
import type { Lines } from '../layout/lines.ts'
import { frameOfDrawing } from '../layout/drawings.ts'
import { SheetMetrics } from '../layout/sheet-metrics.ts'
import { frozenColour, gridColour, paneInstructions, paneNotes } from '../layout/view.ts'
import { columnLetters, quotedSheet, writeBox, type Box } from '../model/address.ts'
import type { ColumnKey, RowKey } from '../model/ids.ts'
import { largest } from '../model/extremes.ts'
import { inheritedStyle } from '../model/inherited-style.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import { cellReply, formulaText, shownText } from './cell-reply.ts'
import { boxName, filledBox, notThere, spotAt, type Spotted } from './places.ts'

export interface Room { readonly width: number; readonly height: number }
interface Keys { readonly row: RowKey; readonly column: ColumnKey }
type Why = (sheet: SheetReader, spots: readonly Keys[]) => (spot: Keys) => string | undefined
interface Part { readonly stays: number; readonly from: number; readonly to: number; readonly earlier: number }
interface Along { readonly from: number; readonly to: number; readonly last: number; readonly room: number; readonly frozen: number }

const usual: Readonly<Room> = { width: 900, height: 600 }
const margin = 2, fewestRows = 8, fewestColumns = 5, before = 3, slack = 1e-6
const firstThatFits = (lines: Lines, last: number, room: number): number => { const at = lines.at(Math.max(0, lines.end(last) - room)); return lines.end(last) - lines.start(at) <= room + slack ? at : Math.min(last, at + 1) }
function partOf(lines: Lines, { from, to, last, room, frozen }: Along): Part {
  const stays = lines.start(frozen + 1) < room / 2 ? frozen : 0, left = room - lines.start(stays + 1), first = stays + 1, isNear = lines.end(Math.min(to, last)) - lines.start(first) <= left || to <= stays
  const wanted = isNear ? first : Math.max(first, from === to ? from - before : from), start = Math.max(first, Math.min(wanted, firstThatFits(lines, last, left))), fits = lines.between(lines.start(start), lines.start(start) + left).filter((at) => lines.end(at) - lines.start(start) <= left + slack)
  return { stays, from: start, to: Math.min(last, Math.max(fits.at(-1) ?? start, start)), earlier: start <= first ? first : Math.max(first, firstThatFits(lines, start - 1, left)) }
}
const linesOf = (lines: Lines, { stays, from, to }: Part, name: (at: number) => string): readonly Placed[] => {
  const shift = lines.start(from) - lines.start(stays + 1), positions = [...(stays === 0 ? [] : lines.between(0, lines.start(stays + 1))), ...lines.between(lines.start(from), lines.end(to))]
  return positions.map((position) => ({ position, name: name(position), at: round(lines.start(position) - (position > stays ? shift : 0)), size: round(lines.size(position)) }))
}
type Placed = GridLine & { readonly position: number }
function drawn(metrics: SheetMetrics, rows: readonly Placed[], columns: readonly Placed[], down: Part, across: Part): readonly Instruction[] {
  const halves = (lines: readonly Placed[], { stays }: Part): readonly (readonly Placed[])[] => [lines.filter((l) => l.position <= stays), lines.filter((l) => l.position > stays)].filter((l) => l.length > 0), out: Instruction[] = []
  for (const r of halves(rows, down)) for (const c of halves(columns, across)) {
    const [top, left] = [r[0], c[0]], [bottom, right] = [r.at(-1), c.at(-1)]
    if (top === undefined || left === undefined || bottom === undefined || right === undefined) continue
    const inside = paneInstructions(metrics, { rows: r.map((l) => l.position), columns: c.map((l) => l.position) }, { gridLines: metrics.sheet.parts.view.gridLines ? gridColour : undefined })
    out.push({ kind: 'clip', path: rectangle(left.at, top.at, right.at + right.size - left.at, bottom.at + bottom.size - top.at), inside: [{ kind: 'group', matrix: [1, 0, 0, 1, left.at - metrics.columns.start(left.position), top.at - metrics.rows.start(top.position)], inside }] })
  }
  const wide = endOf(columns), high = endOf(rows), x = endOf(columns.filter((l) => l.position <= across.stays)), y = endOf(rows.filter((l) => l.position <= down.stays)), edge = (path: string): Instruction => ({ kind: 'path', path, fill: { kind: 'solid', colour: frozenColour } })
  return [...out, ...(across.stays === 0 ? [] : [edge(rectangle(x - 0.75, 0, 0.75, high))]), ...(down.stays === 0 ? [] : [edge(rectangle(0, y - 0.75, wide, 0.75))])]
}
const endOf = (lines: readonly GridLine[]): number => { const last = lines.at(-1); return last === undefined ? 1 : last.at + last.size }
const round = (n: number): number => Math.round(n * 100) / 100
function reachOf(metrics: SheetMetrics): { readonly rows: number; readonly columns: number } {
  const { rows, columns, sheet } = metrics, used = filledBox(sheet), frames = sheet.parts.drawings.flatMap((d) => frameOfDrawing(d, metrics) ?? [])
  return { rows: largest(frames.map((f) => rows.at(f.y + f.height) + 1), Math.max(used.toRow + margin, fewestRows)), columns: largest(frames.map((f) => columns.at(f.x + f.width) + 1), Math.max(used.toColumn + 1, fewestColumns)) }
}
const visibleSheets = (book: WorkbookReader): readonly SheetReader[] => book.sheets.filter((s) => s.visibility === 'visible')
function askedFor(book: WorkbookReader, place: string | undefined): Spotted | Refusal {
  const first = visibleSheets(book)[0] ?? book.sheets[0]
  if (place === undefined) return first === undefined ? refuse('invalid', 'This workbook has no sheets') : { sheet: first, box: { fromRow: 1, toRow: 1, fromColumn: 1, toColumn: 1 }, whole: 'sheet' }
  const found = spotAt(book, place)
  return found === undefined ? notThere(book, place) : found.whole === 'sheet' ? { ...found, box: { fromRow: 1, toRow: 1, fromColumn: 1, toColumn: 1 } } : found
}
function turnsOf(book: WorkbookReader, sheet: SheetReader): Turns {
  const all = visibleSheets(book), at = all.findIndex((s) => s.id === sheet.id), previous = all[at - 1], next = all[at + 1]
  return { number: at + 1, of: all.length, ...(previous === undefined ? {} : { before: quotedSheet(previous.name) }), ...(next === undefined || at < 0 ? {} : { after: quotedSheet(next.name) }) }
}
function furtherOf(sheet: SheetReader, down: Part, across: Part, reach: { readonly rows: number; readonly columns: number }): Further {
  const high = down.to - down.from + 1, wide = across.to - across.from + 1, first = { row: down.stays + 1, column: across.stays + 1 }, named = (box: Partial<Box>): string => `${quotedSheet(sheet.name)}!${writeBox({ fromRow: down.from, toRow: down.to, fromColumn: across.from, toColumn: across.to, ...box })}`
  return {
    ...(down.from <= first.row ? {} : { above: named({ fromRow: down.earlier, toRow: down.from - 1 }) }), ...(down.to >= reach.rows ? {} : { below: named({ fromRow: down.to + 1, toRow: Math.min(reach.rows, down.to + high) }) }),
    ...(across.from <= first.column ? {} : { left: named({ fromColumn: across.earlier, toColumn: across.from - 1 }) }), ...(across.to >= reach.columns ? {} : { right: named({ fromColumn: across.to + 1, toColumn: Math.min(reach.columns, across.to + wide) }) }),
  }
}
function cellsOf(metrics: SheetMetrics, rows: readonly number[], columns: readonly number[], why: Why): readonly GridCell[] {
  const { book, sheet, merges } = metrics, spots = rows.flatMap((row) => columns.flatMap((column) => {
    const merge = merges.at(row, column), keys = { row: sheet.rows.keyAt(row), column: sheet.columns.keyAt(column) }
    return merge !== undefined && (merge.fromRow !== row || merge.fromColumn !== column) ? [] : [{ row, column, merge, keys: keys.row === undefined || keys.column === undefined ? undefined : { row: keys.row, column: keys.column } }]
  })), whyNot = why(sheet, spots.flatMap((s) => s.keys ?? []))
  return spots.flatMap(({ row, column, merge, keys }) => {
    const cell = keys === undefined ? undefined : sheet.cell(keys.row, keys.column), no = keys === undefined ? undefined : whyNot(keys), at = `${columnLetters(column)}${row}`, spot = { sheet, row, column }, style = keys === undefined ? 0 : cell?.style ?? inheritedStyle(sheet, keys.row, keys.column), { numberFormat: format, quoted } = book.style(style)
    const across = merge === undefined ? 1 : columns.filter((c) => c >= merge.fromColumn && c <= merge.toColumn).length, down = merge === undefined ? 1 : rows.filter((r) => r >= merge.fromRow && r <= merge.toRow).length
    const formula = cell === undefined ? undefined : formulaText(book, spot, cell), { value, error, lastKnown } = cellReply(book, spot, cell), held = value ?? error ?? lastKnown, isPlain = held === undefined && no === undefined && merge === undefined && format === 'General'
    return isPlain ? [] : [{ at, shown: shownText(book, cell), ...(held === undefined ? {} : { value: held }), ...(formula === undefined ? {} : { formula }), ...(format === 'General' ? {} : { format }), ...(quoted === true ? { quoted } : {}), ...(across > 1 ? { across } : {}), ...(down > 1 ? { down } : {}), ...(no === undefined ? {} : { why: no }) }]
  })
}

export function seenSheet(book: WorkbookReader, place: string | undefined, fonts: FontBook, why: Why, room = usual): SeenSheet | Refusal {
  const asked = askedFor(book, place)
  if (isRefusal(asked)) return asked
  const { sheet, box, whole } = asked, metrics = new SheetMetrics(book, sheet, fonts), reach = reachOf(metrics), { frozen } = metrics
  const down = partOf(metrics.rows, { from: box.fromRow, to: box.toRow, last: Math.max(reach.rows, box.fromRow + margin), room: room.height, frozen: frozen.rows }), across = partOf(metrics.columns, { from: box.fromColumn, to: box.toColumn, last: Math.max(reach.columns, box.fromColumn + 1), room: room.width, frozen: frozen.columns })
  const rows = linesOf(metrics.rows, down, String), columns = linesOf(metrics.columns, across, columnLetters), width = endOf(columns), height = endOf(rows)
  const positions = { rows: rows.map((r) => r.position), columns: columns.map((c) => c.position) }, bare = ({ name, at, size }: Placed): GridLine => ({ name, at, size })
  return {
    kind: 'grid', place: whole === 'sheet' && place !== undefined ? quotedSheet(sheet.name) : boxName({ sheet, whole: 'cells', box: { fromRow: down.from, toRow: down.to, fromColumn: across.from, toColumn: across.to } }), name: sheet.name,
    page: { title: sheet.name, width, height, instructions: drawn(metrics, rows, columns, down, across), notExact: paneNotes(metrics, positions) }, media: (name) => { const bytes = book.keptPart(name); return bytes === undefined ? undefined : { bytes, type: 'application/octet-stream' } },
    turns: turnsOf(book, sheet), ...(whole === 'sheet' ? {} : { about: writeBox(box, whole) }), further: furtherOf(sheet, down, across, reach),
    grid: { sheet: quotedSheet(sheet.name), date1904: book.calculation.date1904, rows: rows.map(bare), columns: columns.map(bare), cells: cellsOf(metrics, positions.rows, positions.columns, why) },
  }
}

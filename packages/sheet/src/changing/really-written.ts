import type { RawEdit, Recorded, Touch } from '@office/core'
import { columnLetters, type Box } from '../model/address.ts'
import { boxIn, contains, crosses } from '../model/boxes.ts'
import type { Area, Cell } from '../model/cell.ts'
import type { ColumnKey, RowKey, SheetId } from '../model/ids.ts'
import { placeOfArea, placeOfCell, placeOfNote, placeOfRows, placeOfTable, readAreaName } from '../model/place.ts'
import { largest } from '../model/extremes.ts'
import { tableBoxes } from '../model/table-area.ts'
import { boxAt } from '../model/source-pieces.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import { heldOn, whyTogether, type Held } from './kept-apart.ts'
import type { OpenSheet } from './on-the-rich-workbook.ts'

export interface Happened { readonly edit: RawEdit; readonly change: Recorded; readonly before: OpenSheet; readonly after: OpenSheet }
interface Written { readonly says: string; readonly probe: readonly Touch[] }
type Spot = readonly [RowKey, ColumnKey]
const looked = 40, further = 60, grows: ReadonlySet<string> = new Set(['setCells', 'copyCells', 'fillCells', 'linkTo', 'setHyperlink', 'insertRows', 'insertColumns'])
const namesByContent: ReadonlySet<string> = new Set(['replaceText', 'updateLinks', 'setOutsideLinks'])
const constant = (cell: Cell | undefined): unknown => (cell === undefined || cell.spilledFrom !== undefined ? null : cell.formula === undefined ? cell.typed : 'a formula')
const byName = (_: string, value: unknown): unknown => (typeof value !== 'object' || value === null || Array.isArray(value) ? value : Object.fromEntries(Object.entries(value).sort(([a], [b]) => (a < b ? -1 : 1))))
const different = (a: unknown, b: unknown): boolean => JSON.stringify(a ?? null, byName) !== JSON.stringify(b ?? null, byName)
const named = (sheet: SheetReader, [row, column]: Spot): string => `${sheet.name}!${columnLetters(sheet.columns.positionOf(column) ?? 0)}${sheet.rows.positionOf(row) ?? 0}`
const keysIn = (sheet: SheetReader, box: Box | undefined): readonly Spot[] => {
  const spots: Spot[] = []
  for (let r = box?.fromRow ?? 1; r <= Math.min(box?.toRow ?? 0, further); r++) for (let c = box?.fromColumn ?? 1; c <= Math.min(box?.toColumn ?? 0, further); c++) { const row = sheet.rows.keyAt(r), column = sheet.columns.keyAt(c); if (row !== undefined && column !== undefined) spots.push([row, column]) }
  return spots
}
const spread = <T>(sheet: SheetReader, items: readonly T[], boxes: (item: T) => readonly (Box | undefined)[], says: (item: T) => unknown): ReadonlyMap<string, { readonly spot: Spot; readonly held: readonly string[] }> => {
  const found = new Map<string, { readonly spot: Spot; readonly held: readonly string[] }>()
  for (const item of items) for (const spot of boxes(item).flatMap((box) => keysIn(sheet, box))) { const key = spot.join('/'), here = found.get(key); found.set(key, { spot, held: [...here?.held ?? [], String(says(item))].sort() }) }
  return found
}
const changedSpots = (a: ReturnType<typeof spread>, b: ReturnType<typeof spread>): readonly Spot[] => [...new Set([...a.keys(), ...b.keys()])].flatMap((key) => { const one = a.get(key), two = b.get(key), spot = one?.spot ?? two?.spot; return spot !== undefined && different(one?.held, two?.held) ? [spot] : [] })

function onSheet(book: WorkbookReader, later: WorkbookReader, sheet: SheetReader, now: SheetReader, edit: string): readonly Written[] {
  const found: Written[] = [], { id } = sheet, near = (on: SheetReader, [row, column]: Spot): boolean => (on.rows.positionOf(row) ?? looked + 1) <= looked && (on.columns.positionOf(column) ?? looked + 1) <= looked, there = (spot: Spot): boolean => near(sheet, spot) && (near(now, spot) || !stays(spot)), stays = ([row, column]: Spot): boolean => now.rows.positionOf(row) !== undefined && now.columns.positionOf(column) !== undefined
  const add = (what: string, spot: Spot, ...probe: readonly Touch[]): void => { if (there(spot)) found.push({ says: `${what} ${named(sheet, spot)}`, probe }) }
  const cellsOf = (on: SheetReader): readonly Spot[] => [...on.filledRows].flatMap(([row, line]) => [...line.keys()].map((column): Spot => [row, column]))
  for (const spot of new Map([...cellsOf(sheet), ...cellsOf(now)].map((s) => [s.join('/'), s])).values()) {
    const was = sheet.cell(...spot), is = stays(spot) ? now.cell(...spot) : undefined, at = placeOfCell(id, ...spot)
    if (different(constant(was), constant(is))) add('content', spot, { writes: at, what: 'content' })
    if (stays(spot) && was !== undefined && is !== undefined && different({ ...book.style(was.style), quoted: undefined }, { ...later.style(is.style), quoted: undefined })) add('look', spot, { writes: at, what: 'format' })
  }
  const areas = (on: SheetReader) => (list: readonly Area[]): readonly (Box | undefined)[] => list.map((area) => boxIn(on, area)), kinds: readonly (readonly [string, (on: SheetReader) => ReturnType<typeof spread>])[] = [
    ['merge', (on) => spread(on, on.parts.merges, (m) => areas(on)([m]), () => 'merged')], ['hyperlink', (on) => spread(on, on.parts.links, (l) => areas(on)([l.area]), (l) => l.to)],
    ['input rule', (on) => spread(on, on.parts.inputRules, (r) => areas(on)(r.areas), (r) => r.id)], ['format rule', (on) => spread(on, on.parts.formatRules, (r) => areas(on)(r.areas), (r) => r.id)], ['table', (on) => spread(on, on.parts.tables, (t) => areas(on)([t.area]), (t) => t.id)],
  ]
  for (const [what, of] of kinds) if (what !== 'table' || !grows.has(edit)) for (const spot of changedSpots(of(sheet), of(now))) if (stays(spot) && !(what === 'merge' && edit.startsWith('delete'))) add(what, spot, { writes: placeOfCell(id, ...spot), what: 'format' })
  const notes = (on: SheetReader): ReadonlyMap<string, { readonly spot: Spot; readonly held: readonly string[] }> => new Map(on.parts.notes.map((n) => [`${n.row}/${n.column}`, { spot: [n.row, n.column] as const, held: [n.text] }]))
  for (const spot of changedSpots(notes(sheet), notes(now))) if (stays(spot)) add('note', spot, { writes: placeOfNote(id, ...spot), what: 'content' }, { uses: placeOfCell(id, ...spot), what: 'existence' })
  for (const row of new Set([...sheet.rowSizes.keys(), ...now.rowSizes.keys()])) if (sheet.rows.positionOf(row) !== undefined && now.rows.positionOf(row) !== undefined && (sheet.rowSizes.get(row)?.hidden === true) !== (now.rowSizes.get(row)?.hidden === true)) found.push({ says: `hidden row ${sheet.name}!${sheet.rows.positionOf(row) ?? 0}`, probe: [{ writes: placeOfRows(id, row), what: 'format' }] })
  for (const table of sheet.parts.tables) if (now.parts.tables.find((t) => t.id === table.id)?.name !== table.name) found.push({ says: `table ${table.name}`, probe: [{ uses: placeOfTable(id, table.id), what: 'existence' }, { uses: placeOfArea(id, table.area), what: 'existence' }] })
  const cited = (file: WorkbookReader, on: SheetReader): ReturnType<typeof spread> => spread(on, [...file.margin.sources.map((s) => ({ at: s.at, says: s.id.replace(/(?<=.)x.*$/, '') })), ...file.margin.links.map((l) => ({ at: l.at, says: l.id }))], (s) => [boxAt(on, s.at)], (s) => s.says)
  const before = cited(book, sheet), after = cited(later, now)
  for (const spot of changedSpots(before, after)) {
    const was = before.get(spot.join('/'))?.held ?? [], is = after.get(spot.join('/'))?.held ?? []
    if (edit !== 'removeSource' && was.some((x) => !is.includes(x))) add('source or link gone', spot, { uses: placeOfCell(id, ...spot), what: 'content' })
    else if (edit !== 'removeSource') add('source or link', spot, { writes: placeOfCell(id, ...spot), what: 'content' })
  }
  const remarks = (file: WorkbookReader, on: SheetReader): ReturnType<typeof spread> => spread(on, file.margin.comments, (c) => [boxAt(on, c.at)], (c) => c.id)
  for (const spot of changedSpots(remarks(book, sheet), remarks(later, now))) add('comment', spot, { writes: placeOfArea(id, { fromRow: spot[0], toRow: spot[0], fromColumn: spot[1], toColumn: spot[1] }), what: 'existence' })
  return found
}
export function unsaidWrites({ edit, change, before, after }: Happened): readonly string[] {
  return before.reader.sheets.flatMap((sheet) => { const now = after.reader.sheet(sheet.id); return now === undefined ? [] : onSheet(before.reader, after.reader, sheet, now, edit.edit) }).filter(({ probe }) => !before.clashes(change.touched, probe)).map((w) => w.says)
}

interface Named { readonly sheet: SheetId; readonly box: Box }
function namedAt(book: WorkbookReader, said: string, asked: string): Named | undefined {
  const table = asked === 'sheet' ? undefined : book.sheets.flatMap((sheet) => tableBoxes(sheet).flatMap(({ table: { name }, box }) => (name.toLowerCase() === said.toLowerCase() ? [{ sheet: sheet.id, box }] : [])))[0], at = book.anchorFor(said), alone = book.sheetNamed(said), sheet = at === undefined ? undefined : book.sheets.find((s) => s.id === readAreaName(at)?.sheet), box = at === undefined || sheet === undefined ? undefined : boxAt(sheet, at)
  return table ?? (alone !== undefined ? { sheet: alone.id, box: { fromRow: 1, fromColumn: 1, toRow: alone.used.rows, toColumn: alone.used.columns } } : sheet === undefined || box === undefined ? undefined : { sheet: sheet.id, box })
}
const sizedBy = (edit: RawEdit, book: WorkbookReader): { readonly rows: number; readonly columns: number } => {
  const values: unknown = edit['values'], from = typeof edit['from'] === 'string' ? namedAt(book, edit['from'], 'from')?.box : undefined
  if (Array.isArray(values)) return { rows: values.length, columns: largest(values.map((v: unknown) => (Array.isArray(v) ? v.length : 1)), 1) }
  return from === undefined ? { rows: 1, columns: 1 } : { rows: from.toRow - from.fromRow + 1, columns: from.toColumn - from.fromColumn + 1 }
}
function namedBy(edit: RawEdit, book: WorkbookReader): readonly Named[] {
  const { rows, columns } = sizedBy(edit, book)
  return Object.entries(edit).flatMap(([asked, value]) => { const spot = typeof value === 'string' ? namedAt(book, value, asked) ?? namedAt(book, `${value}:${value.slice(value.lastIndexOf('!') + 1)}`, asked) : undefined; return spot === undefined ? [] : [{ sheet: spot.sheet, box: { ...spot.box, toRow: Math.max(spot.box.toRow, spot.box.fromRow + rows - 1), toColumn: Math.max(spot.box.toColumn, spot.box.fromColumn + columns - 1) } }] })
}
const numbersIn = (book: WorkbookReader): ReadonlyMap<string, number> => {
  const found = new Map<string, number>()
  for (const sheet of book.sheets) for (const line of sheet.filledRows.values()) for (const cell of line.values()) if (cell.formula === undefined && cell.spilledFrom === undefined && cell.typed !== null) { const key = JSON.stringify(cell.typed); found.set(key, (found.get(key) ?? 0) + 1) }
  return found
}
export function lostElsewhere({ edit, before, after }: Happened): readonly string[] {
  if (namesByContent.has(edit.edit)) return []
  const places = namedBy(edit, before.reader), was = numbersIn(before.reader), is = numbersIn(after.reader), spared = new Map<string, string[]>(), asked = new Map<string, number>()
  for (const sheet of before.reader.sheets) for (const [row, line] of sheet.filledRows) for (const [column, cell] of line) {
    const now = after.reader.sheet(sheet.id), box = boxIn(sheet, { fromRow: row, toRow: row, fromColumn: column, toColumn: column }), key = JSON.stringify(cell.typed)
    if (cell.typed === null || cell.formula !== undefined || cell.spilledFrom !== undefined || box === undefined || (is.get(key) ?? 0) >= (was.get(key) ?? 0)) continue
    if (places.some((p) => p.sheet === sheet.id && contains(p.box, box))) { asked.set(key, (asked.get(key) ?? 0) + 1); continue }
    if (now === undefined || now.rows.positionOf(row) === undefined || now.columns.positionOf(column) === undefined || different(constant(cell), constant(now.cell(row, column)))) spared.set(key, [...spared.get(key) ?? [], `${named(sheet, [row, column])} ${key}`])
  }
  return [...spared].flatMap(([key, spots]) => ((was.get(key) ?? 0) - (is.get(key) ?? 0) > (asked.get(key) ?? 0) ? spots : []))
}
const pairsOn = (book: WorkbookReader): readonly string[] => book.sheets.flatMap((sheet) => { const held = heldOn(sheet).filter((h) => h.kind !== 'spill'); return held.flatMap((one, i) => held.slice(i + 1).flatMap((other) => (crosses(one.box, other.box) && whyTogether(sheet, [one], [other]) !== undefined ? [`${sheet.name}: ${saidHeld(one)} over ${saidHeld(other)}`] : []))) })
const saidHeld = ({ kind, name, box }: Held): string => `${kind} ${name ?? ''}${columnLetters(box.fromColumn)}${box.fromRow}:${columnLetters(box.toColumn)}${box.toRow}`
export function newOverlaps({ before, after }: Happened): readonly string[] { return pairsOn(before.reader).length > 0 ? [] : pairsOn(after.reader) }

import { likeness, pairLines, placeFrom, type LineToMatch, type Pairing } from '@office/core'
import { runsInOrder } from '../changing/sorting.ts'
import { areaIn } from '../model/boxes.ts'
import type { SheetId } from '../model/ids.ts'
import type { WorkbookReader } from '../model/workbook.ts'
import { readAreaName, placeOfRows } from '../model/place.ts'
import { shownAt } from '../read/places.ts'
import { movesIn, stepsFor, type Way } from './lines-in-order.ts'
import { columnLines, hasConstant, rowLines, rowsOf } from './sheet-lines.ts'
import { marginOn, type SheetPair } from './structure.ts'
import type { Taking } from './taking.ts'

const sameWhen = 0.5, largestTwins = 20, mostMoves = 60, sortedWhen = 3
const asTheyStand = (lines: readonly LineToMatch[]): Pairing => ({ oldOf: lines.map((_, i) => i), gone: [], moved: [], unsure: [], twins: [] })
const areAsBefore = (old: readonly LineToMatch[], now: readonly LineToMatch[]): boolean => old.length === now.length && old.every((line, i) => likeness(line.words, now[i]?.words ?? []) >= sameWhen)
const withoutMoves = (pairing: Pairing, howMany: number): Pairing => {
  const moved = new Set(pairing.moved), oldOf = pairing.oldOf.map((i, j) => (moved.has(j) ? undefined : i)), stay = new Set(oldOf)
  return { ...pairing, oldOf, gone: Array.from({ length: howMany }, (_, i) => i).filter((i) => !stay.has(i)), moved: [] }
}
function put(taking: Taking, where: { readonly sheet: string; readonly way: Way; readonly across: number }, pairing: Pairing, howMany: number): boolean {
  for (const { edits, otherwise } of stepsFor(where, pairing, howMany)) if (!taking.both(edits) && (otherwise === undefined || !otherwise.every((e) => taking.both([e])))) return false
  return true
}
function sorted(book: WorkbookReader, id: SheetId, from: number, order: readonly number[], across: number): unknown {
  const sheet = book.sheet(id), area = sheet === undefined ? undefined : areaIn(sheet, { fromRow: from, toRow: from + order.length - 1, fromColumn: 1, toColumn: across }), keys = order.flatMap((at) => sheet?.rows.keyAt(at) ?? [])
  return area === undefined || keys.length !== order.length ? undefined : { sheet: id, area, order: runsInOrder(keys), by: [], oldIsFine: true }
}
function putSorted(taking: Taking, { mine, gave }: SheetPair, { oldOf, gone }: Pairing, across: number): boolean {
  const moved = oldOf.flatMap((i, j) => (i === j ? [] : [j])), from = moved[0], to = moved.at(-1)
  if (gone.length > 0 || oldOf.includes(undefined) || from === undefined || to === undefined) return false
  const order = oldOf.slice(from, to + 1).map((i) => (i ?? 0) + 1)
  return taking.putBoth('sort', sorted(taking.mine.reader, mine, from + 1, order, across), sorted(taking.gave.reader, gave, from + 1, order, across))
}
export function matchLines(taking: Taking, { mine, gave, came }: SheetPair): void {
  const before = taking.mine.reader, here = before.sheet(mine), old = taking.gave.reader.sheet(gave), now = taking.came.sheet(came)
  if (here === undefined || old === undefined || now === undefined) return
  const cited = marginOn(taking, mine).map((place) => ({ place, at: shownAt(before, place) ?? 'A place that is gone', row: rowAt(place), column: columnAt(place) })), nowRows = rowsOf(now), oldColumns = columnLines(rowsOf(old)), nowColumns = columnLines(nowRows)
  const { used } = old, columns = areAsBefore(oldColumns, nowColumns) ? asTheyStand(nowColumns) : pairLines(oldColumns, nowColumns), fresh = new Set(columns.oldOf.flatMap((i, j) => (i === undefined ? [j + 1] : []))), said = (column: number): number | undefined => (fresh.has(column) ? undefined : column)
  const columnsFit = put(taking, { sheet: here.name, way: 'columns', across: Math.max(1, used.rows) }, columns, oldColumns.length), oldRows = rowLines(rowsOf(old), columnsFit ? said : (c) => c), nowLines = rowLines(nowRows, columnsFit ? said : (c) => c), found = pairLines(oldRows, nowLines), width = Math.max(1, old.used.columns), rows = movesIn(found) > mostMoves ? withoutMoves(found, oldRows.length) : found
  const keys = oldRows.map((_, i) => here.rows.keyAt(i + 1)), isSorted = movesIn(found) >= sortedWhen && putSorted(taking, { mine, gave, came }, found, width), rowsFit = isSorted || put(taking, { sheet: here.name, way: 'rows', across: width }, rows, oldRows.length)
  if (!columnsFit || !rowsFit) taking.note(`Rows or columns of "${here.name}" came, went or moved in a way that cannot be done here. The cells were compared place by place instead`)
  const rowGone = new Set(isSorted ? [] : rows.gone), columnGone = new Set(columns.gone), guessed = new Set(rows.unsure.map((j) => rows.oldOf[j])), twins = rows.twins.filter((t) => t.old.length <= largestTwins && hasConstant(oldRows[t.old[0] ?? 0]?.words ?? [])), alike = new Set(twins.flatMap((t) => t.old))
  for (const twin of alike) { const key = keys[twin]; if (key !== undefined) taking.twin(placeOfRows(mine, key)) }
  for (const { place, at, row, column } of cited) {
    const r = row - 1, c = column - 1
    if (!columnsFit || !rowsFit) taking.ask(place, 'Rows or columns around this changed in the file, and it is not sure that this still belongs to the same number', at)
    else if (rowGone.has(r) || columnGone.has(c)) taking.ask(place, `The ${rowGone.has(r) ? 'row' : 'column'} of this is not in the file any more, or we did not find it again`, at)
    else if (guessed.has(r)) taking.ask(place, 'This row has another name and other numbers in the file. We took it for the same row because of where it is', at)
    else if (alike.has(r)) taking.ask(place, 'Several rows were the same, and one of them changed in the file. We cannot tell for sure which one', at)
  }
  function rowAt(place: string): number { const lines = readAreaName(placeFrom(place))?.rows; return lines === undefined ? 0 : here?.rows.positionOf(lines.from) ?? 0 }
  function columnAt(place: string): number { const lines = readAreaName(placeFrom(place))?.columns; return lines === undefined ? 0 : here?.columns.positionOf(lines.from) ?? 0 }
}

import { Result } from 'effect'
import {
  readAs,
  namesInShort,
  type CellReply,
  type ChangedPlace,
  type ChangesAsked,
  type Place,
  type Recorded,
  type WhatChanged,
} from '@office/core'
import { whereItShows } from '@office/draw'
import { calculatorOf } from '../calculator/calculate.ts'
import { rulesBroken } from '../calculator/input-rules.ts'
import { readBack, RecordedResults, type RecordedCell } from '../calculator/settle.ts'
import type { Box } from '../model/address.ts'
import { cellsIn, compact, contains } from '../model/boxes.ts'
import { isError, shownValue, type Cell, type Result as Worth, type Scalar } from '../model/cell.ts'
import { placeOfCell } from '../model/place.ts'
import { westernWords, type Words } from '../file/macro-letters.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import { withoutNoise } from '../model/digits.ts'
import { cellAt, cellReply, textOf } from './cell-reply.ts'
import { chartsMoved } from './chart-replies.ts'
import { underMacros } from './moved-under-macros.ts'
import { pivotsOutOfDate } from './pivots-out-of-date.ts'
import { boxName, cellName, placeOfSpot, shownAt, spotIn, type Spotted } from './places.ts'

interface Moved {
  readonly sheet: SheetReader
  readonly row: number
  readonly column: number
  readonly place: Place
  readonly cell: Cell
  readonly was: Worth | undefined
  readonly rank: number
  readonly size: number
  readonly isWritten: boolean
}
const oneByOne = 10,
  mostRanges = 12
const valueOf = (result: Worth | undefined): Scalar =>
  result === undefined || result.state === 'missing' ? null : 'value' in result ? result.value : result.lastKnown
const inWords = (result: Worth | undefined): string =>
  JSON.stringify([result?.state === 'saved' ? 'calculated' : result?.state, withoutNoise(valueOf(result))])
const sizeOfMove = (a: Scalar, b: Scalar): number =>
  typeof a === 'number' && typeof b === 'number'
    ? Math.abs(a - b) / Math.max(Math.abs(a), Math.abs(b), Number.MIN_VALUE)
    : 1
const boxAt = (row: number, column: number): Box => ({ fromRow: row, toRow: row, fromColumn: column, toColumn: column })
const withoutFormula = ({ formula: _formula, ...reply }: CellReply): CellReply => reply
const bySheet = (spots: readonly Spotted[]): ReadonlyMap<SheetReader, readonly Spotted[]> =>
  Map.groupBy(spots, (s) => s.sheet)
const cellsOf = (results: unknown): readonly (readonly [string, RecordedCell])[] => {
  const read = readAs(RecordedResults, results)
  return Result.isSuccess(read)
    ? read.success.sheets.flatMap(({ sheet, cells }) => cells.map((c) => [sheet, c] as const))
    : []
}
const rangesOf = (cells: readonly Cellish[]): readonly Spotted[] =>
  [...Map.groupBy(cells, (c) => c.sheet)].flatMap(([sheet, its]) =>
    compact(its.map((c) => boxAt(c.row, c.column))).map((box) => ({ sheet, box, whole: 'cells' as const })),
  )

export function changedPlaces(
  book: WorkbookReader,
  recorded: Recorded,
  { read, most, each }: ChangesAsked,
  words: Words = westernWords,
): WhatChanged {
  const written = [
      ...new Set(
        recorded.touched.flatMap((t) =>
          'writes' in t && t.what !== 'meaning' ? [whereItShows(book.margin, t.writes)] : [],
        ),
      ),
    ],
    areas: Spotted[] = [],
    other: ChangedPlace[] = [],
    spots: Spotted[] = []
  for (const place of written) {
    const spot = spotIn(book, place),
      at = shownAt(book, place)
    if (spot !== undefined) spots.push(spot)
    if (spot?.whole === 'cells') areas.push(spot)
    else if (at !== undefined) other.push({ place, shownAt: at, wrote: true })
  }
  const single = new Set(
      areas.filter((s) => cellsIn(s.box) === 1).map((s) => cellName(s.sheet, s.box.fromRow, s.box.fromColumn)),
    ),
    wide = bySheet(areas.filter((s) => cellsIn(s.box) > 1))
  const reads = [...read].flatMap((place) => {
      const spot = spotIn(book, place)
      return spot === undefined ? [] : [{ ...spot, place }]
    }),
    readOn = bySheet(reads)
  const isWritten = (sheet: SheetReader, row: number, column: number): boolean =>
    single.has(cellName(sheet, row, column)) || (wide.get(sheet) ?? []).some((s) => contains(s.box, boxAt(row, column)))
  const before = new Map(
      cellsOf(recorded.resultsBefore).map(([sheet, cell]) => [`${sheet}/${cell[0]}/${cell[1]}`, readBack(cell)]),
    ),
    moved: Moved[] = [],
    errors: { readonly place: string; readonly error: string }[] = []
  for (const [id, [rowKey, columnKey]] of cellsOf(recorded.results)) {
    const sheet = book.sheets.find((s) => s.id === id),
      row = sheet?.rows.positionOf(rowKey),
      column = sheet?.columns.positionOf(columnKey),
      cell = sheet?.cell(rowKey, columnKey),
      was = before.get(`${id}/${rowKey}/${columnKey}`)
    if (
      sheet === undefined ||
      row === undefined ||
      column === undefined ||
      cell === undefined ||
      inWords(was) === inWords(cell.result)
    )
      continue
    const now = shownValue(cell)
    if (isError(now)) errors.push({ place: cellName(sheet, row, column), error: textOf(book, now, cell) })
    const its = isWritten(sheet, row, column)
    if (its && each !== true) continue
    const isRead = (readOn.get(sheet) ?? []).some((s) => contains(s.box, boxAt(row, column)))
    moved.push({
      sheet,
      row,
      column,
      place: placeOfCell(sheet.id, rowKey, columnKey),
      cell,
      was,
      rank: isError(now) && !isError(valueOf(was)) ? 0 : isRead ? 1 : 2,
      size: sizeOfMove(valueOf(was), now),
      isWritten: its,
    })
  }
  const inOrder = moved.toSorted((a, b) => (a.rank === b.rank ? b.size - a.size : a.rank - b.rank)),
    shown = inOrder.slice(0, most),
    rest = inOrder.slice(most)
  const { places, left } = writtenBy(book, areas, most - shown.length)
  const found = [
    ...shown.map((m): ChangedPlace => {
      const old = valueOf(m.was)
      return {
        place: m.place,
        shownAt: cellName(m.sheet, m.row, m.column),
        ...(old === null ? {} : { was: textOf(book, old, m.cell) }),
        now: withoutFormula(cellReply(book, m, m.cell)),
        ...(m.isWritten ? { wrote: true as const } : {}),
      }
    }),
    ...places,
    ...other.slice(0, mostRanges),
  ]
  const more = rest.length + left.length + Math.max(0, other.length - mostRanges),
    where = rangesOf([...rest, ...left])
  return {
    places: found,
    moved: recorded.moved,
    errors: errors.slice(0, most),
    notes: [
      ...(more === 0
        ? []
        : [
            `${more} more places changed, by less than these or where you had read nothing: ${where.length === 0 ? 'other places' : namesInShort(where.map(boxName))}. Read them before you say what they hold`,
          ]),
      ...circles(book, moved, isWritten),
      ...rulesNow(book, recorded),
      ...underMacros(book, recorded, words),
      ...pivotsOutOfDate(book, new Set([...spots, ...moved].map(({ sheet }) => sheet.id))),
      ...chartsMoved(book, recorded, [...spots, ...rangesOf(moved)]),
    ],
    notWritten: new Set(
      reads
        .filter((r) => moved.some((m) => m.sheet === r.sheet && contains(r.box, boxAt(m.row, m.column))))
        .map((r) => r.place),
    ),
  }
}
function circles(
  book: WorkbookReader,
  moved: readonly Moved[],
  isWritten: (sheet: SheetReader, row: number, column: number) => boolean,
): readonly string[] {
  const calculator = calculatorOf(book),
    changed = new Set(moved.map((m) => m.place)),
    { loops, loopCount } = book.calculation
  const inCircle = (calculator?.loops() ?? []).flatMap((at): readonly (Cellish & { readonly isSettled: boolean })[] => {
    const sheet = book.sheet(at.sheet),
      row = sheet?.rows.positionOf(at.row),
      column = sheet?.columns.positionOf(at.column)
    if (sheet === undefined || row === undefined || column === undefined) return []
    const node = calculator?.workings.cells.keyed(at.sheet, at.row, at.column, false)
    const isSettled = loops && node?.iteration?.state !== 'limit'
    return isWritten(sheet, row, column) || (!isSettled && changed.has(placeOfCell(at.sheet, at.row, at.column)))
      ? [{ sheet, row, column, isSettled }]
      : []
  })
  const found = inCircle.filter((c) => !c.isSettled)
  if (found.length === 0)
    return inCircle.length === 0
      ? []
      : [
          `${namesInShort(rangesOf(inCircle).map(boxName))} ${inCircle.length === 1 ? 'is' : 'are'} part of a circular calculation, which has settled because loops are on. If you did not mean a circle, change the formulas`,
        ]
  const where = namesInShort(rangesOf(found).map(boxName))
  return [
    loops
      ? `A circular calculation has not settled after ${loopCount} rounds, so do not trust ${where}. Change the formulas, or raise loopCount with setCalculation`
      : `Circular formulas: ${where} depend on each other and have no result. Change the formulas, or turn on loops with setCalculation if the circle is meant`,
  ]
}
function rulesNow(book: WorkbookReader, { touched }: Recorded): readonly string[] {
  const written = new Set(touched.flatMap((t) => ('writes' in t && t.what === 'content' ? [t.writes] : [])))
  const broken = rulesBroken(
    book,
    [...written].flatMap((place) => {
      const spot = spotIn(book, place)
      return spot?.whole === 'cells' ? [spot] : []
    }),
  )
  return broken === undefined ? [] : [broken.message]
}
interface Cellish {
  readonly sheet: SheetReader
  readonly row: number
  readonly column: number
}
function writtenBy(
  book: WorkbookReader,
  areas: readonly Spotted[],
  room: number,
): { readonly places: readonly ChangedPlace[]; readonly left: readonly Cellish[] } {
  const wide = areas.filter((s) => cellsIn(s.box) > 1),
    whole = wide.filter(
      (s, i) =>
        !wide.some(
          (o, j) => i !== j && o.sheet === s.sheet && contains(o.box, s.box) && (j < i || !contains(s.box, o.box)),
        ),
    ),
    cells = areas
      .filter((s) => cellsIn(s.box) === 1)
      .map(({ sheet, box }): Cellish => ({ sheet, row: box.fromRow, column: box.fromColumn }))
  const typed = cells.filter((c) => cellAt(c)?.formula === undefined),
    worked = cells.filter((c) => cellAt(c)?.formula !== undefined),
    isFew = typed.length <= oneByOne,
    results = worked.slice(0, Math.max(0, room))
  const entry = (s: Spotted, now?: CellReply): readonly ChangedPlace[] => {
    const place = placeOfSpot(s)
    return place === undefined
      ? []
      : [{ place, shownAt: boxName(s), ...(now === undefined ? {} : { now: withoutFormula(now) }), wrote: true }]
  }
  return {
    left: worked.slice(results.length),
    places: [
      ...[...results, ...(isFew ? typed : [])].flatMap((c) =>
        entry({ sheet: c.sheet, box: boxAt(c.row, c.column), whole: 'cells' }, cellReply(book, c)),
      ),
      ...[...(isFew ? [] : rangesOf(typed)), ...whole].slice(0, mostRanges).flatMap((s) => entry(s)),
    ],
  }
}

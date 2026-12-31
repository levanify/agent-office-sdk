import { Schema } from 'effect'
import {
  taking,
  Amount,
  UserText,
  type SettleContext,
  type Settled,
  type SettledMidway,
  type Touch,
} from '@office/core'
import { Area, Scalar, type Result } from '../model/cell.ts'
import { filledIn } from '../model/filled-cells.ts'
import { ColumnKey, RowKey, SheetId } from '../model/ids.ts'
import type { Workbook } from '../model/open-workbook.ts'
import { spotIn } from '../model/spotted.ts'
import type { WorkbookReader } from '../model/workbook.ts'
import { meaningMoved } from './moved-words.ts'
import {
  calculatorOf,
  type MovedMoment,
  type MovedResult,
  type PlacedCell,
  type Spilled,
  type StartingValue,
} from './calculate.ts'

const Letter = Schema.Literals(['c', 's', 'm', 'o', 'x', '-', '?'])
const RecordedCell = Schema.Union([
  Schema.Tuple([RowKey, ColumnKey, Letter]),
  Schema.Tuple([RowKey, ColumnKey, Letter, Scalar]),
])
const RecordedSpill = taking({
  row: RowKey,
  column: ColumnKey,
  from: Schema.optional(taking({ row: RowKey, column: ColumnKey })),
  area: Schema.optional(Area),
})
const RecordedMoment = taking({ to: Schema.NullOr(UserText), from: Schema.NullOr(UserText) })
const Results = taking({
  random: Schema.optional(Amount),
  moment: Schema.optional(RecordedMoment),
  sheets: Schema.Array(
    taking({ sheet: SheetId, cells: Schema.Array(RecordedCell), spills: Schema.optional(Schema.Array(RecordedSpill)) }),
  ),
})
const readResults = Schema.decodeUnknownSync(Results)
export const RecordedResults = taking({
  ...Results.fields,
  earlier: Schema.optional(Schema.Array(taking({ editsBefore: Schema.Natural, results: Results }))),
})
const readRecordedResults = Schema.decodeUnknownSync(RecordedResults)
export type RecordedCell = typeof RecordedCell.Type
type RecordedSpill = typeof RecordedSpill.Type
interface RecordedSheet {
  readonly sheet: SheetId
  readonly cells: readonly RecordedCell[]
  readonly spills?: readonly RecordedSpill[]
}

function written(row: RowKey, column: ColumnKey, result: Result | undefined): RecordedCell {
  switch (result?.state) {
    case undefined:
      return [row, column, '-']
    case 'missing':
      return [row, column, 'x']
    case 'calculated':
      return [row, column, 'c', scalar(result.value)]
    case 'saved':
      return [row, column, 's', scalar(result.value)]
    case 'may_be_old':
      return [row, column, 'm', scalar(result.lastKnown)]
    case 'out_of_date':
      return [row, column, 'o', scalar(result.lastKnown)]
  }
}
const scalar = (value: typeof Scalar.Encoded): typeof Scalar.Type =>
  typeof value === 'number' ? Schema.decodeUnknownSync(Amount)(value) : Schema.decodeUnknownSync(Scalar)(value)
export function readBack([, , letter, value = null]: RecordedCell): Result | undefined {
  switch (letter) {
    case '-':
    case '?':
      return undefined
    case 'x':
      return { state: 'missing' }
    case 'c':
      return { state: 'calculated', value }
    case 's':
      return { state: 'saved', value }
    case 'm':
      return { state: 'may_be_old', lastKnown: value }
    case 'o':
      return { state: 'out_of_date', lastKnown: value }
  }
}
const keyOf = ({ sheet, row, column }: PlacedCell): string => `${sheet}/${row}/${column}`
function recorded(
  moved: readonly MovedResult[],
  which: 'before' | 'after',
  typed: ReadonlySet<string>,
): readonly RecordedSheet[] {
  const cellOf = (m: MovedResult): RecordedCell =>
    which === 'before' && (m.before === undefined || m.before.state === 'missing') && typed.has(keyOf(m))
      ? [m.row, m.column, '?']
      : written(m.row, m.column, m[which])
  return [...Map.groupBy(moved, (m) => m.sheet)].map(([sheet, here]) => {
    const spills = here.flatMap(({ row, column, spill }) =>
      spill === undefined ? [] : [spilled(row, column, spill[which])],
    )
    return { sheet, cells: here.map(cellOf), ...(spills.length === 0 ? {} : { spills }) }
  })
}
const spilled = (row: RowKey, column: ColumnKey, { from, area }: Spilled): RecordedSpill => ({
  row,
  column,
  ...(from === undefined ? {} : { from }),
  ...(area === undefined ? {} : { area }),
})

const momentMoved = (moment: MovedMoment): { readonly moment?: MovedMoment } =>
  moment.to === moment.from ? {} : { moment }
export const settledNow = (book: WorkbookReader): boolean => calculatorOf(book)?.settled ?? true
export const catchUp = (book: Workbook): void => {
  if (!book.settled) calculatorOf(book)?.fallBehind(book.takeTouched(), [], [], false)
}
export function settleWorkbook(book: Workbook, { now, fresh, atMost }: SettleContext): Settled | undefined {
  const calculator = calculatorOf(book)
  if (calculator === undefined)
    throw new Error('This workbook is not being calculated. Call startCalculating when it opens, before the first edit')
  const { random: seed, moment: from = null } = book.calculation,
    touched = book.takeTouched(),
    typed = new Set(touched.cells.map(keyOf)),
    moved = calculator.recalculate({ touched, now, fresh, atMost }),
    { random: drawn, moment: to = null } = book.calculation
  const unfinished = calculator.unfinished ? { unfinished: true } : {}
  if (moved.length === 0 && seed === drawn && from === to)
    return calculator.unfinished ? { after: undefined, before: undefined, count: 0, ...unfinished } : undefined
  const random = (n: Amount): { readonly random?: Amount } => (seed === drawn ? {} : { random: n })
  return {
    after: { ...random(drawn), ...momentMoved({ to, from }), sheets: recorded(moved, 'after', typed) },
    before: { ...random(seed), ...momentMoved({ to: from, from: to }), sheets: recorded(moved, 'before', typed) },
    count: moved.length,
    meant: meaningMoved(book, moved),
    ...unfinished,
  }
}
function writtenIn(book: WorkbookReader, touched: readonly Touch[]): readonly PlacedCell[] {
  const places = new Set(
    touched.flatMap((touch) => ('writes' in touch && touch.what !== 'format' ? [touch.writes] : [])),
  )
  return [...places].flatMap((place) => {
    const spot = spotIn(book, place)
    return spot === undefined
      ? []
      : [...filledIn(spot.sheet, spot.box)].map(({ row, column }) => ({ sheet: spot.sheet.id, row, column }))
  })
}
export function joinedResults(
  book: WorkbookReader,
  early: readonly SettledMidway[],
  last: Settled | undefined,
  touched: readonly Touch[],
): Settled {
  const all = last === undefined ? early : [...early, last],
    earlier = early.flatMap(({ editsBefore, before }) =>
      before === undefined ? [] : [{ editsBefore, results: readResults(before) }],
    )
  const told = (which: 'before' | 'after') =>
      all.flatMap((s) => (s[which] === undefined ? [] : [readRecordedResults(s[which])])),
    first = new Map<string, RecordedCell>(),
    firstSpill = new Map<string, RecordedSpill>(),
    places = new Map<string, PlacedCell>(),
    spills = new Set<string>()
  for (const { sheets } of told('before'))
    for (const { sheet, cells, spills: areas } of sheets) {
      for (const cell of cells) {
        const [row, column] = cell,
          place = { sheet, row, column },
          key = keyOf(place)
        places.set(key, place)
        if (!first.has(key)) first.set(key, cell)
      }
      for (const s of areas ?? []) {
        const key = keyOf({ sheet, row: s.row, column: s.column })
        spills.add(key)
        if (!firstSpill.has(key)) firstSpill.set(key, s)
      }
    }
  const count = places.size
  if (early.some((s) => s.count > 0))
    for (const place of writtenIn(book, touched)) if (!places.has(keyOf(place))) places.set(keyOf(place), place)
  const now = (
    key: string,
    { sheet, row, column }: PlacedCell,
  ): readonly [RecordedCell, RecordedSpill | undefined] | undefined => {
    const on = book.sheet(sheet),
      cell = on?.cell(row, column),
      spilling = spills.has(key)
    if (
      on === undefined ||
      (cell === undefined ? !spilling : cell.formula === undefined && cell.spilledFrom === undefined)
    )
      return undefined
    return [
      written(row, column, cell?.result),
      spilling ? spilled(row, column, { from: cell?.spilledFrom, area: cell?.formula?.area }) : undefined,
    ]
  }
  const gathered = (
    of: (key: string, place: PlacedCell) => readonly [RecordedCell, RecordedSpill | undefined] | undefined,
  ): readonly RecordedSheet[] => {
    const all = [...places].flatMap(([key, place]) => {
      const found = of(key, place)
      return found === undefined ? [] : [{ sheet: place.sheet, cell: found[0], spill: found[1] }]
    })
    return [...new Set(all.map((a) => a.sheet))].map((sheet) => {
      const here = all.filter((a) => a.sheet === sheet),
        areas = here.flatMap((a) => a.spill ?? [])
      return { sheet, cells: here.map((a) => a.cell), ...(areas.length === 0 ? {} : { spills: areas }) }
    })
  }
  const seeds = told('before').flatMap((r) => r.random ?? []),
    random = (n: Amount | undefined): { readonly random?: Amount } => (n === undefined ? {} : { random: n })
  const moments = told('before').flatMap((r) => r.moment ?? []),
    [earliest] = moments,
    to = book.calculation.moment ?? null,
    moved = earliest === undefined ? { to, from: to } : { to, from: earliest.to }
  if (places.size === 0 && seeds.length === 0 && moved.to === moved.from)
    return { after: undefined, before: undefined, count: 0 }
  return {
    after: {
      ...random(seeds.length === 0 ? undefined : book.calculation.random),
      ...momentMoved(moved),
      sheets: gathered(now),
    },
    before: {
      ...random(seeds[0]),
      ...momentMoved({ to: moved.from, from: moved.to }),
      sheets: gathered((key) => {
        const cell = first.get(key)
        return cell === undefined ? undefined : [cell, firstSpill.get(key)]
      }),
      ...(earlier.length === 0 ? {} : { earlier }),
    },
    count,
  }
}
export function startFrom(book: Workbook, results: unknown): void {
  const { sheets, moment } = readRecordedResults(results),
    starts = sheets.flatMap(({ sheet, cells }) =>
      cells.flatMap((cell): readonly StartingValue[] => {
        const [row, column] = cell,
          was = readBack(cell)
        return was?.state === 'calculated' || was?.state === 'saved' ? [{ sheet, row, column, value: was.value }] : []
      }),
    )
  const uncertain = book.touched.offered.some((item) => item.value === undefined)
    ? sheets.flatMap(({ sheet, cells }) =>
        cells.flatMap((cell): readonly StartingValue[] => {
          const [row, column] = cell,
            was = readBack(cell)
          return was?.state === 'may_be_old' ? [{ sheet, row, column, value: was.lastKnown }] : []
        }),
      )
    : []
  calculatorOf(book)?.startFrom(starts, moment, uncertain)
}
export function putEarlier(book: Workbook, results: unknown, editsBefore: number): void {
  for (const one of (readRecordedResults(results).earlier ?? []).toReversed())
    if (one.editsBefore === editsBefore) putResults(book, one.results)
}
export function putResults(book: Workbook, results: unknown): void {
  const { random, moment, sheets } = readRecordedResults(results),
    places: PlacedCell[] = [],
    unsure: PlacedCell[] = []
  if (random !== undefined) book.putCalculation({ ...book.calculation, random })
  if (moment !== undefined) book.putMoment(moment.to ?? undefined)
  let restored: Set<string> | undefined
  let anySpills = false
  for (const { sheet, cells, spills } of sheets) {
    if (book.sheet(sheet) === undefined) continue
    const placed = new Map((spills ?? []).map((s) => [`${s.row}/${s.column}`, s]))
    anySpills ||= placed.size > 0
    for (const cell of cells) {
      const [row, column] = cell,
        spill = placed.get(`${row}/${column}`),
        result = readBack(cell)
      places.push({ sheet, row, column })
      if (cell[2] === '?') {
        restored ??= new Set(book.touched.cells.map(keyOf))
        if (restored.has(keyOf({ sheet, row, column }))) continue
        unsure.push({ sheet, row, column })
        if (book.sheet(sheet)?.cell(row, column)?.formula !== undefined)
          book.putResult(sheet, row, column, { state: 'missing' })
        if (spill !== undefined) book.putSpillArea(sheet, row, column, spill.area)
        continue
      }
      if (spill !== undefined && book.sheet(sheet)?.cell(row, column)?.formula === undefined)
        book.putSpill(sheet, row, column, spill.from, result)
      else {
        book.putResult(sheet, row, column, result)
        if (spill !== undefined) book.putSpillArea(sheet, row, column, spill.area)
      }
    }
  }
  calculatorOf(book)?.fallBehind(book.takeTouched(), places, unsure, anySpills)
}

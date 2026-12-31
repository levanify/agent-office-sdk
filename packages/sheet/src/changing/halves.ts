import { giving, listOf, record, type StoredEdit, ownData } from '@office/core'
import { Link } from '@office/draw'
import { Schema } from 'effect'
import { areaIn, boxIn, sizeOf } from '../model/boxes.ts'
import { Area } from '../model/cell.ts'
import type { Box } from '../model/address.ts'
import { SheetId } from '../model/ids.ts'
import type { WorkbookReader } from '../model/workbook.ts'
import { Pasted } from './paste.ts'
import { Steps, type Step } from './step.ts'
import { Writes } from './writes.ts'

const Written = giving({ writes: Writes }),
  Placed = giving({ pasted: Pasted, bring: Schema.optional(Schema.Unknown) }),
  Replaced = giving({ sheets: listOf(record({ sheet: SheetId, writes: Writes })) })
const Ranged = giving({ sheet: SheetId, area: Area }),
  Looked = giving({ change: giving({ borders: Schema.optional(Schema.Unknown) }) }),
  Linked = giving({ links: listOf(Link) })

const readLinked = ownData(Linked)
const readLooked = ownData(Looked)
const readReplaced = ownData(Replaced)
const readSteps = ownData(Steps)
const readPlaced = ownData(Placed)
const readWritten = ownData(Written)
const readRanged = ownData(Ranged)
const apart: ReadonlySet<Step['do']> = new Set(['cells', 'results', 'rowSizes', 'columnSizes'])
type Pair<T> = readonly [T, T]
const cut = <T>(all: readonly T[]): Pair<readonly T[]> | undefined =>
  all.length < 2 ? undefined : [all.slice(0, all.length >> 1), all.slice(all.length >> 1)]
const withList = <T>(list: readonly T[], make: (some: readonly T[]) => unknown): Pair<unknown> | undefined => {
  const two = cut(list)
  return two === undefined ? undefined : [make(two[0]), make(two[1])]
}

function halfOfPasted(recorded: unknown): Pair<unknown> | undefined {
  const { pasted, bring, ...rest } = readPlaced(recorded),
    two = cut(pasted.writes),
    [first] = two ?? []
  if (two === undefined || first === undefined) return undefined
  const spot = ({ row, column }: { readonly row: number; readonly column: number }): string => `${row}/${column}`,
    inFirst = new Set(first.map(spot)),
    { looks } = pasted
  const of = (writes: typeof pasted.writes, isFirst: boolean): Pasted => ({
    ...pasted,
    writes,
    ...(looks === undefined
      ? {}
      : { looks: { ...looks, cells: looks.cells.filter((c) => inFirst.has(spot(c)) === isFirst) } }),
  })
  return [
    { ...rest, ...(bring === undefined ? {} : { bring }), pasted: of(two[0], true) },
    { ...rest, pasted: of(two[1], false) },
  ]
}
function halvesOfBox(box: Box): Pair<Box> | undefined {
  const { rows, columns } = sizeOf(box),
    row = box.fromRow + (rows >> 1),
    column = box.fromColumn + (columns >> 1)
  if (rows > 1)
    return [
      { ...box, toRow: row - 1 },
      { ...box, fromRow: row },
    ]
  return columns > 1
    ? [
        { ...box, toColumn: column - 1 },
        { ...box, fromColumn: column },
      ]
    : undefined
}
function halfOfArea(book: WorkbookReader, recorded: unknown): Pair<unknown> | undefined {
  const its = readRanged(recorded),
    sheet = book.sheet(its.sheet),
    box = sheet === undefined ? undefined : boxIn(sheet, its.area),
    two = box === undefined ? undefined : halvesOfBox(box)
  if (sheet === undefined || two === undefined) return undefined
  const [first, second] = two.map((half) => areaIn(sheet, half))
  return first === undefined || second === undefined
    ? undefined
    : [
        { ...its, area: first },
        { ...its, area: second },
      ]
}
function halfOfStep(step: Step): Pair<Step> | undefined {
  if (step.do === 'cells') {
    const two = cut(step.cells)
    return two === undefined
      ? undefined
      : [
          { ...step, cells: two[0] },
          { ...step, cells: two[1] },
        ]
  }
  if (step.do === 'results') {
    const two = cut(step.cells)
    return two === undefined
      ? undefined
      : [
          { ...step, cells: two[0] },
          { ...step, cells: two[1] },
        ]
  }
  if (step.do === 'rowSizes') {
    const two = cut(step.items)
    return two === undefined
      ? undefined
      : [
          { ...step, items: two[0] },
          { ...step, items: two[1] },
        ]
  }
  if (step.do === 'columnSizes') {
    const two = cut(step.items)
    return two === undefined
      ? undefined
      : [
          { ...step, items: two[0] },
          { ...step, items: two[1] },
        ]
  }
  return undefined
}
function halfOfSteps(recorded: unknown): Pair<unknown> | undefined {
  const { steps } = readSteps(recorded),
    [only] = steps
  if (!steps.every((s) => apart.has(s.do))) return undefined
  const whole = withList(steps, (some) => ({ steps: some }))
  if (whole !== undefined || only === undefined) return whole
  const two = halfOfStep(only)
  return two === undefined ? undefined : [{ steps: [two[0]] }, { steps: [two[1]] }]
}
function halfOfSheets(recorded: unknown): Pair<unknown> | undefined {
  const { sheets, ...rest } = readReplaced(recorded),
    [only] = sheets
  return (
    withList(sheets, (some) => ({ ...rest, sheets: some })) ??
    (only === undefined ? undefined : withList(only.writes, (writes) => ({ ...rest, sheets: [{ ...only, writes }] })))
  )
}
function recordedHalves(book: WorkbookReader, { edit, recorded }: StoredEdit): Pair<unknown> | undefined {
  switch (edit) {
    case 'setCells': {
      const its = readWritten(recorded)
      return withList(its.writes, (writes) => ({ ...its, writes }))
    }
    case 'fillCells':
    case 'copyCells':
    case 'setReferences':
      return halfOfPasted(recorded)
    case 'replaceText':
      return halfOfSheets(recorded)
    case 'clearCells':
      return halfOfArea(book, recorded)
    case 'setStyle':
      return readLooked(recorded).change.borders === undefined ? halfOfArea(book, recorded) : undefined
    case 'linkTo': {
      const its = readLinked(recorded)
      return withList(its.links, (links) => ({ ...its, links }))
    }
    case 'putBack':
      return halfOfSteps(recorded)
    default:
      return undefined
  }
}
export const halvesOf = (book: WorkbookReader, edit: StoredEdit): readonly StoredEdit[] | undefined =>
  recordedHalves(book, edit)?.map((recorded) => ({ ...edit, recorded }))

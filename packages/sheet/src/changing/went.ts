import { giving, readAs, listOf, record, type Place, placeFrom, type Recorded } from '@office/core'
import { Result, Schema } from 'effect'
import { runsOf, type Run } from '../model/axis.ts'
import { ColumnKey, columnKey, RowKey, rowKey, SheetId } from '../model/ids.ts'
import { areaName, readAreaName } from '../model/place.ts'

const blockFields = () => record({ rows: runsOf(RowKey), columns: runsOf(ColumnKey) })
export const wentFields = () => ({
  sheet: SheetId,
  onto: SheetId,
  sorted: Schema.optional(Schema.Literal(true)),
  parts: listOf(record({ from: Schema.optional(blockFields()), to: Schema.optional(blockFields()) })),
})
export const Went = Schema.suspend(() => record(wentFields()))
const readWent = Schema.decodeUnknownSync(Went)
export type Went = typeof Went.Type
type Part = Went['parts'][number]

export const backwards = ({ sheet, onto, sorted, parts }: Went): Went => ({
  sheet: onto,
  onto: sheet,
  ...(sorted === undefined ? {} : { sorted }),
  parts: parts.map(({ from, to }): Part => ({
    ...(to === undefined ? {} : { from: to }),
    ...(from === undefined ? {} : { to: from }),
  })),
})

const InUndo = giving({ steps: Schema.Array(giving({ do: Schema.String })) })
const Ways = Schema.Array(Went)
const readWaysText = Schema.decodeUnknownSync(Schema.fromJsonString(Ways))
export const wentIn = (recorded: Pick<Recorded, 'edits' | 'undo'>): string | undefined => {
  const ways = waysIn(recorded)
  return ways.length === 0 ? undefined : JSON.stringify(ways)
}
function stepsIn(recorded: unknown): readonly Went[] {
  const its = readAs(InUndo, recorded)
  return Result.isSuccess(its)
    ? its.success.steps.flatMap(({ do: what, ...went }) => (what === 'went' ? [readWent(went)] : []))
    : []
}
const waysIn = ({ edits, undo }: Pick<Recorded, 'edits' | 'undo'>): readonly Went[] =>
  edits.flatMap(({ edit, recorded }, i) =>
    edit === 'putBack'
      ? stepsIn(recorded)
      : stepsIn(undo[undo.length - 1 - i]?.recorded)
          .toReversed()
          .map(backwards),
  )

interface Placed {
  readonly first: number
  readonly count: number
  readonly start: number
}
class Line {
  readonly #inOrder: readonly Placed[]
  readonly #byKey: readonly Placed[]
  constructor(runs: readonly Run<string>[]) {
    let start = 0
    this.#inOrder = runs.map(({ first, count }) => {
      const placed = { first, count, start }
      start += count
      return placed
    })
    this.#byKey = [...this.#inOrder].sort((a, b) => a.first - b.first)
  }
  readonly indexOf = (key: number): number | undefined => {
    const run = lastWhere(this.#byKey, (r) => r.first <= key)
    return run === undefined || key >= run.first + run.count ? undefined : run.start + key - run.first
  }
  readonly at = (index: number): number | undefined => {
    const run = lastWhere(this.#inOrder, (r) => r.start <= index)
    return run === undefined || index >= run.start + run.count ? undefined : run.first + index - run.start
  }
}
function lastWhere(list: readonly Placed[], fits: (one: Placed) => boolean): Placed | undefined {
  let low = 0,
    high = list.length
  while (low < high) {
    const middle = (low + high) >> 1,
      one = list[middle]
    if (one !== undefined && fits(one)) low = middle + 1
    else high = middle
  }
  return list[low - 1]
}

interface Cell {
  readonly sheet: string
  readonly row: number
  readonly column: number
}
interface Lines {
  readonly rows: Line
  readonly columns: Line
}
const linesOf = (block: Part['from']): Lines | undefined =>
  block === undefined ? undefined : { rows: new Line(block.rows), columns: new Line(block.columns) }
class Route {
  readonly went: Went
  readonly #parts: readonly { readonly from: Lines | undefined; readonly to: Lines | undefined }[]
  constructor(went: Went) {
    this.went = went
    this.#parts = went.parts.map(({ from, to }) => ({ from: linesOf(from), to: linesOf(to) }))
  }
  of({ sheet, row, column }: Cell): Cell | 'gone' {
    if (sheet === this.went.sheet)
      for (const { from, to } of this.#parts) {
        const down = from?.rows.indexOf(row),
          across = from?.columns.indexOf(column)
        if (down === undefined || across === undefined) continue
        const nextRow = to?.rows.at(down),
          nextColumn = to?.columns.at(across)
        return nextRow === undefined || nextColumn === undefined
          ? 'gone'
          : { sheet: this.went.onto, row: nextRow, column: nextColumn }
      }
    return sheet === this.went.onto &&
      this.#parts.some(({ to }) => to?.rows.indexOf(row) !== undefined && to.columns.indexOf(column) !== undefined)
      ? 'gone'
      : { sheet, row, column }
  }
}
interface Ends {
  readonly from: Cell
  readonly to: Cell
}
const isSame = (a: Cell, b: Cell): boolean => a.sheet === b.sheet && a.row === b.row && a.column === b.column
function endsAfter({ from, to }: Ends, route: Route): Ends | 'gone' {
  if (route.went.sorted === true && from.row !== to.row) return { from, to }
  const first = route.of(from),
    last = isSame(from, to) ? first : route.of(to)
  if (first === 'gone' || last === 'gone' || first.sheet !== last.sheet) return 'gone'
  const inLine =
      first.row - last.row === from.row - to.row || (first.column === from.column && last.column === to.column),
    level = first.column - last.column === from.column - to.column || (first.row === from.row && last.row === to.row)
  return inLine && level ? { from: first, to: last } : 'gone'
}

export interface Happened {
  readonly id: string
  readonly revision: number
  readonly undoes: readonly string[]
  readonly ways: string
}
interface Stretch {
  readonly id: string
  readonly revision: number
  readonly undoes: ReadonlySet<string>
  readonly route: Route
}
interface Lost {
  readonly id: string
  readonly by: Went
}
const stretchesOf = ({ id, revision, undoes, ways }: Happened): readonly Stretch[] =>
  readWaysText(ways).map((went) => ({
    id,
    revision,
    undoes: new Set(undoes),
    route: new Route(went),
  }))
const runsSaid = (block: Part['from']): string =>
  block === undefined
    ? ''
    : [block.rows, block.columns].map((runs) => runs.map((r) => `${r.first}+${r.count}`).join(',')).join('/')
const inWords = ({ sheet, onto, parts }: Went): string =>
  `${sheet}>${onto}:${parts.map(({ from, to }) => `${runsSaid(from)}>${runsSaid(to)}`).join(';')}`
export interface Followed {
  readonly at: Place | undefined
  readonly hasMoved: boolean
}
export function trailOf(
  happened: readonly Happened[],
  way: 'on' | 'back' = 'on',
): (place: Place, since: number) => Followed {
  const stretches =
    way === 'on'
      ? happened.flatMap(stretchesOf)
      : happened.toReversed().flatMap((h) =>
          stretchesOf(h)
            .toReversed()
            .map((s) => ({ ...s, undoes: new Set<string>(), route: new Route(backwards(s.route.went)) })),
        )
  return (place, since) => {
    const named = readAreaName(place)
    if (named?.rows === undefined || named.columns === undefined) return { at: place, hasMoved: false }
    const { sheet, rows, columns } = named
    let ends: Ends = {
        from: { sheet, row: rows.from, column: columns.from },
        to: { sheet, row: rows.to, column: columns.to },
      },
      lost: Lost | undefined,
      hasMoved = false
    for (const { id, revision, undoes, route } of stretches) {
      if (revision <= since) continue
      if (lost !== undefined) {
        if (undoes.has(lost.id) && inWords(backwards(lost.by)) === inWords(route.went)) lost = undefined
        continue
      }
      const next = endsAfter(ends, route)
      if (next === 'gone') {
        lost = { id, by: route.went }
        continue
      }
      hasMoved ||= !isSame(next.from, ends.from) || !isSame(next.to, ends.to)
      ends = next
    }
    const { from, to } = ends
    return {
      hasMoved,
      at:
        lost === undefined
          ? placeFrom(
              areaName(SheetId.make(from.sheet), {
                fromRow: rowKey(from.row),
                toRow: rowKey(to.row),
                fromColumn: columnKey(from.column),
                toColumn: columnKey(to.column),
              }),
            )
          : undefined,
    }
  }
}

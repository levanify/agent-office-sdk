import type { ErrorValue, Scalar } from '../model/cell.ts'
import { wordKey } from './comparing.ts'
import type { Desk } from './desk.ts'
import { single } from './lambdas.ts'
import { toNumber } from './reading.ts'
import { sortedPlaces, type SortLevel } from './sorting.ts'
import { Block, failures, type Lambda, type Value } from './value.ts'

export interface Measure {
  readonly column: number
  readonly called: string
  readonly lambda: Lambda
}
export interface Line {
  readonly labels: readonly Scalar[]
  readonly places: readonly number[]
  readonly level: number
}
export interface Headed {
  readonly from: number
  readonly shown: boolean
  readonly made: boolean
}
export type Worth = (places: readonly number[], measure: number) => Scalar

const wholeKey = (value: Scalar): string =>
  typeof value === 'string' ? `t${wordKey(value)}` : value === null ? '' : JSON.stringify(value)
export function headedBy(said: number | undefined, values: Block, severalFields: boolean): Headed | undefined {
  if (said === undefined) {
    const has = typeof values.at(0, 0) === 'string' && values.rows > 1 && typeof values.at(1, 0) === 'number'
    return { from: has ? 1 : 0, shown: has && severalFields, made: false }
  }
  const which = Math.trunc(said)
  return which < 0 || which > 3 ? undefined : { from: which % 2, shown: which > 1, made: which === 2 }
}
export function placesKept(rows: number, from: number, filter: Block | undefined): readonly number[] | ErrorValue {
  const all = Array.from({ length: rows - from }, (_, i) => i + from)
  if (filter === undefined) return all
  const length = Math.max(filter.rows, filter.columns)
  if (Math.min(filter.rows, filter.columns) !== 1 || (length !== rows && length !== rows - from)) return failures.value
  const shift = length === rows ? 0 : from,
    kept: number[] = []
  for (const place of all) {
    const at = place - shift,
      said = toNumber(filter.columns === 1 ? filter.at(at, 0) : filter.at(0, at))
    if (typeof said !== 'number') return said
    if (said !== 0) kept.push(place)
  }
  return kept
}
export function measuresOf(run: Lambda, columns: number): readonly Measure[] {
  const all = run.several ?? [{ called: '', lambda: run }]
  if (all.length === columns) return all.map((one, column) => ({ ...one, column }))
  return Array.from({ length: columns }, (_, column) => all.map((one) => ({ ...one, column }))).flat()
}
export function worthOf(
  desk: Desk,
  values: Block,
  measures: readonly Measure[],
  compared: (places: readonly number[]) => readonly number[],
): Worth {
  const taken = (places: readonly number[], column: number): Value =>
    new Block(
      places.length,
      1,
      places.map((r) => values.at(r, column)),
    )
  return (places, index) => {
    const measure = measures[index]
    if (measure === undefined) return failures.value
    desk.spend(places.length)
    const mine = taken(places, measure.column),
      both = measure.lambda.least === 2
    return single(measure.lambda.run(both ? [mine, taken(compared(places), measure.column)] : [mine]), desk)
  }
}
export interface Arrangement {
  readonly fields: Block
  readonly places: readonly number[]
  readonly orders: readonly number[]
  readonly depth: number
  readonly flat: boolean
  readonly worth: Worth
}
export function linesOf(arrangement: Arrangement): readonly Line[] {
  const { fields, places, orders, depth, flat, worth } = arrangement,
    { columns } = fields,
    lines: Line[] = [],
    top = depth < 0,
    totals = Math.min(Math.abs(depth), flat ? 1 : columns),
    label = (at: number, level: number): readonly Scalar[] =>
      Array.from({ length: columns }, (_, c) => (c < level ? fields.at(at, c) : ''))
  const grouped = (from: readonly number[], keyOf: (place: number) => string): readonly (readonly number[])[] => {
    const found = new Map<string, number[]>()
    for (const place of from) {
      const key = keyOf(place),
        group = found.get(key)
      if (group === undefined) found.set(key, [place])
      else group.push(place)
    }
    return [...found.values()]
  }
  const ordered = (
    groups: readonly (readonly number[])[],
    shown: readonly number[],
  ): readonly (readonly number[])[] => {
    const field = (column: number) => (i: number) => fields.at(groups[i]?.[0] ?? 0, column),
      levels: SortLevel[] = orders.flatMap((order): SortLevel[] => {
        const column = Math.abs(order) - 1
        if (column >= columns) return [{ order: Math.sign(order), at: (i) => worth(groups[i] ?? [], column - columns) }]
        return shown.includes(column) ? [{ order: Math.sign(order), at: field(column) }] : []
      })
    for (const column of shown) levels.push({ order: 1, at: field(column) })
    return sortedPlaces(groups.length, levels).flatMap((i) => (groups[i] === undefined ? [] : [groups[i]]))
  }
  const walk = (from: readonly number[], level: number): void => {
    for (const group of ordered(
      grouped(from, (place) => wholeKey(fields.at(place, level))),
      [level],
    )) {
      const first = group[0] ?? 0
      if (level === columns - 1) {
        lines.push({ labels: label(first, columns), places: group, level: columns })
        continue
      }
      const own = level + 1 < totals ? { labels: label(first, level + 1), places: group, level: level + 1 } : undefined
      if (own !== undefined && top) lines.push(own)
      walk(group, level + 1)
      if (own !== undefined && !top) lines.push(own)
    }
  }
  if (flat) {
    const all = Array.from({ length: columns }, (_, c) => c),
      keyOf = (place: number): string => all.map((c) => wholeKey(fields.at(place, c))).join('\u0000')
    for (const group of ordered(grouped(places, keyOf), all))
      lines.push({ labels: label(group[0] ?? 0, columns), places: group, level: columns })
  } else walk(places, 0)
  if (totals === 0) return lines
  const whole: Line = {
    labels: Array.from({ length: columns }, (_, c) => (c === 0 ? (totals > 1 ? 'Grand Total' : 'Total') : '')),
    places,
    level: 0,
  }
  return top ? [whole, ...lines] : [...lines, whole]
}
export function ordersIn(given: Block | undefined, most: number): readonly number[] | ErrorValue {
  const orders: number[] = []
  for (const value of given?.values ?? []) {
    const order = toNumber(value)
    if (typeof order !== 'number') return order
    const whole = Math.trunc(order)
    if (whole === 0 || Math.abs(whole) > most) return failures.value
    orders.push(whole)
  }
  return orders
}
export const headingsOf = (block: Block, { from, made }: Headed, word: string): readonly Scalar[] =>
  Array.from({ length: block.columns }, (_, c) => (made ? `${word} ${c + 1}` : from === 1 ? block.at(0, c) : ''))

import type { ErrorValue } from '../../model/cell.ts'
import { columnsOf, endsInBlanks, rowsOf, spelledOut } from '../../values/block-parts.ts'
import { defineFunction } from '../../values/define-function.ts'
import type { Desk } from '../../values/desk.ts'
import { toNumber } from '../../values/reading.ts'
import { sortedPlaces, type SortLevel } from '../../values/sorting.ts'
import { failures, type Block } from '../../values/value.ts'

function wholesIn(desk: Desk, given: Block | undefined): readonly number[] | ErrorValue {
  const found: number[] = given !== undefined && endsInBlanks(given) ? [0] : []
  for (const value of given === undefined ? [1] : spelledOut(desk, given).filled.values) {
    const n = toNumber(value, desk.date1904)
    if (typeof n !== 'number') return n
    found.push(Math.trunc(n))
  }
  return found
}
export const sort = defineFunction({
  name: 'SORT',
  takes: ['array', 'array??', 'array??', 'truth?'],
  gives: 'block',
  errors: 'swallowed',
  calculate: (desk, given, byGiven, ordersGiven, across = false) => {
    const from = spelledOut(desk, given),
      by = wholesIn(desk, byGiven),
      orders = wholesIn(desk, ordersGiven),
      wide = across ? from.rows : from.columns,
      levels: SortLevel[] = []
    if ('error' in by) return by
    if ('error' in orders) return orders
    if (orders.length !== 1 && orders.length !== by.length) return failures.value
    for (const [i, place] of by.entries()) {
      const order = orders[orders.length === 1 ? 0 : i] ?? 1
      if (place < 1 || place > wide || (order !== 1 && order !== -1)) return failures.value
      levels.push({ order, at: across ? (c) => from.at(place - 1, c) : (r) => from.at(r, place - 1) })
    }
    return across
      ? columnsOf(from, sortedPlaces(from.filled.columns, levels), from.columns - from.filled.columns)
      : rowsOf(from, sortedPlaces(from.filled.rows, levels), from.rows - from.filled.rows)
  },
})

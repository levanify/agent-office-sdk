import { columnsOf, rowsOf, spelledOut } from '../../values/block-parts.ts'
import { defineFunction } from '../../values/define-function.ts'
import { toNumber } from '../../values/reading.ts'
import { sortedPlaces, type SortLevel } from '../../values/sorting.ts'
import { failures } from '../../values/value.ts'

export const sortby = defineFunction({
  name: 'SORTBY', takes: ['array', 'array*'], least: 2, gives: 'block', errors: 'swallowed',
  calculate: (desk, given, levelsGiven) => {
    const from = spelledOut(desk, given), [first] = levelsGiven, levels: SortLevel[] = []
    if (first === undefined) return failures.value
    const across = first.rows === 1 && first.columns === from.columns && from.columns > 1, length = across ? from.columns : from.rows
    let filled = across ? from.filled.columns : from.filled.rows
    for (let i = 0; i < levelsGiven.length; i += 2) {
      const by = levelsGiven[i], order = levelsGiven[i + 1]?.at(0, 0) ?? 1, way = toNumber(order, desk.date1904)
      if (typeof way !== 'number') return way
      if (by === undefined || (across ? by.rows !== 1 || by.columns !== length : by.columns !== 1 || by.rows !== length) || Math.abs(Math.trunc(way)) !== 1) return failures.value
      const line = spelledOut(desk, by)
      filled = Math.max(filled, across ? line.filled.columns : line.filled.rows)
      levels.push({ order: Math.trunc(way), at: across ? (c) => line.at(0, c) : (r) => line.at(r, 0) })
    }
    const places = sortedPlaces(filled, levels)
    return across ? columnsOf(from, places, length - filled) : rowsOf(from, places, length - filled)
  },
})

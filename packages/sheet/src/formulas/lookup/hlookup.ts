import { defineFunction } from '../../values/define-function.ts'
import { findNearest, findSame, rowOf } from '../../values/finding.ts'
import { Block, Range, failed, failures } from '../../values/value.ts'

export const hlookup = defineFunction({
  name: 'HLOOKUP',
  takes: ['value', 'values', 'number', 'truth?'],
  errors: 'swallowed',
  calculate: (desk, wanted, table, row, nearest = true) => {
    if (!(table instanceof Range || table instanceof Block)) return failed(table) ? table : failures.value
    const first = rowOf(desk, table, 0),
      found = nearest ? findNearest(desk, first, wanted, 'up') : findSame(first, wanted)
    if (typeof found !== 'number') return found
    if (row < 1) return failures.value
    if (Math.trunc(row) > table.rows) return failures.reference
    return rowOf(desk, table, Math.trunc(row) - 1).at(found)
  },
})

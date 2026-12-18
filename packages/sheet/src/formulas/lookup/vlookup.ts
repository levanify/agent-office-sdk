import { defineFunction } from '../../values/define-function.ts'
import { columnOf, findNearest, findSame } from '../../values/finding.ts'
import { Block, Range, failed, failures } from '../../values/value.ts'

export const vlookup = defineFunction({
  name: 'VLOOKUP', takes: ['value', 'values', 'number', 'truth?'], errors: 'swallowed',
  calculate: (desk, wanted, table, column, nearest = true) => {
    if (!(table instanceof Range || table instanceof Block)) return failed(table) ? table : failures.value
    if (column < 1) return failures.value
    if (Math.trunc(column) > table.columns) return failures.reference
    const first = columnOf(desk, table, 0), found = nearest ? findNearest(first, wanted, 'up') : findSame(first, wanted)
    return typeof found === 'number' ? columnOf(desk, table, Math.trunc(column) - 1).at(found) : found
  },
})

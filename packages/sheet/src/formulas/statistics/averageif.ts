import { defineFunction } from '../../values/define-function.ts'
import { sumWhere } from '../../values/totals.ts'
import { Range, failures } from '../../values/value.ts'

export const averageif = defineFunction({
  name: 'AVERAGEIF', takes: ['range', 'value', 'range??'], errors: 'swallowed',
  calculate: (desk, range, wanted, from = range) => {
    const over = desk.range(from.sheet, from.fromRow, from.fromColumn, from.fromRow + range.rows - 1, from.fromColumn + range.columns - 1)
    if (!(over instanceof Range)) return over
    const found = sumWhere(desk, over, [{ range, wanted }])
    return 'error' in found ? found : found.count === 0 ? failures.zero : found.sum / found.count
  },
})

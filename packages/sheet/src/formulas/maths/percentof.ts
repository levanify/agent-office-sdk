import { defineFunction } from '../../values/define-function.ts'
import { numericTotal } from '../../values/totals.ts'
import { failures } from '../../values/value.ts'

export const percentof = defineFunction({
  name: 'PERCENTOF',
  takes: ['values', 'values'],
  errors: 'passed',
  calculate: (desk, subset, all) => {
    const some = numericTotal(desk, [subset], 'sum'),
      whole = numericTotal(desk, [all], 'sum')
    if (typeof some !== 'number') return some
    if (typeof whole !== 'number') return whole
    return whole === 0 ? failures.zero : some / whole
  },
})

import { defineFunction } from '../../values/define-function.ts'
import { sameShape } from '../../values/placing.ts'
import { sumWhere } from '../../values/totals.ts'
import { failures } from '../../values/value.ts'

export const averageifs = defineFunction({
  name: 'AVERAGEIFS', takes: ['range'], again: ['range', 'value'], errors: 'swallowed',
  calculate: (desk, from, pairs) => {
    const conditions = pairs.map(([range, wanted]) => ({ range, wanted }))
    if (!sameShape(from, conditions)) return failures.value
    const found = sumWhere(desk, from, conditions)
    return 'error' in found ? found : found.count === 0 ? failures.zero : found.sum / found.count
  },
})

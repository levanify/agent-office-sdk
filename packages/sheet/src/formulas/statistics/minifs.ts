import { defineFunction } from '../../values/define-function.ts'
import { sameShape } from '../../values/placing.ts'
import { eachWhere } from '../../values/totals.ts'
import { failures, isFailure } from '../../values/value.ts'

export const minifs = defineFunction({
  name: 'MINIFS', takes: ['range'], again: ['range', 'value'], errors: 'swallowed',
  calculate: (desk, from, pairs) => {
    const conditions = pairs.map(([range, wanted]) => ({ range, wanted }))
    if (!sameShape(from, conditions)) return failures.value
    let found: number | undefined
    const problem = eachWhere(desk, from, conditions, (value) => {
      if (isFailure(value)) return value
      if (typeof value === 'number' && (found === undefined || value < found)) found = value
      return undefined
    })
    return problem ?? found ?? 0
  },
})

import { defineFunction } from '../../values/define-function.ts'
import { orNumberError } from '../../values/annuity.ts'
import { eachValue } from '../../values/totals.ts'
import { failures, isFailure } from '../../values/value.ts'

export const fvschedule = defineFunction({
  name: 'FVSCHEDULE', takes: ['strict', 'values'], errors: 'passed',
  calculate: (desk, principal, schedule) => {
    let balance = principal
    const error = eachValue(desk, schedule, (rate) => {
      if (rate === null) return undefined
      if (isFailure(rate)) return rate
      if (typeof rate !== 'number') return failures.value
      balance *= 1 + rate
      return undefined
    })
    return error ?? orNumberError(balance)
  },
})

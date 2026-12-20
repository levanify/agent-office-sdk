import { defineFunction } from '../../values/define-function.ts'
import { firstDepreciation } from '../../values/first-depreciation.ts'

export const amorlinc = defineFunction({
  name: 'AMORLINC', takes: ['strict', 'strict', 'strict', 'strict', 'strict', 'strict', 'strict?'], errors: 'passed',
  calculate: (desk, cost, purchased, first, salvage, period, rate, basis) => {
    const opening = firstDepreciation(desk, cost, purchased, first, salvage, period, rate, basis)
    if ('error' in opening) return opening
    const annual = cost * rate, initial = Math.min(cost - salvage, annual * opening.years)
    return opening.index === 0 ? initial : Math.max(0, Math.min(annual, cost - salvage - initial - annual * (opening.index - 1)))
  },
})

import { defineFunction } from '../../values/define-function.ts'
import { failures } from '../../values/value.ts'
import { orNumberError } from '../../values/annuity.ts'
import { daysToRun } from '../../values/treasury-bills.ts'

export const tbilleq = defineFunction({
  name: 'TBILLEQ', takes: ['strict', 'strict', 'strict'], errors: 'passed',
  calculate: (desk, settlement, maturity, discount) => {
    const days = daysToRun(desk, settlement, maturity)
    if (typeof days !== 'number') return days
    const price = 360 - discount * days
    if (discount <= 0 || price <= 0) return failures.number
    if (days <= 182) return orNumberError(365 * discount / price)
    const fraction = days / Math.max(365, days), gain = discount * days / price
    return orNumberError(2 * gain / (fraction + Math.sqrt(fraction * fraction + (2 * fraction - 1) * gain)))
  },
})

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
    return discount <= 0 || price <= 0 ? failures.number : orNumberError(365 * discount / price)
  },
})

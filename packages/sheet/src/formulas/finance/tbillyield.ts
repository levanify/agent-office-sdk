import { defineFunction } from '../../values/define-function.ts'
import { daysToRun } from '../../values/treasury-bills.ts'
import { failures } from '../../values/value.ts'

export const tbillyield = defineFunction({
  name: 'TBILLYIELD', takes: ['strict', 'strict', 'strict'], errors: 'passed',
  calculate: (desk, settlement, maturity, price) => {
    const days = daysToRun(desk, settlement, maturity)
    return typeof days !== 'number' ? days : price <= 0 ? failures.number : (100 - price) / price * 360 / days
  },
})

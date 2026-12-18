import { defineFunction } from '../../values/define-function.ts'
import { daysToRun } from '../../values/treasury-bills.ts'
import { failures } from '../../values/value.ts'

export const tbillprice = defineFunction({
  name: 'TBILLPRICE', takes: ['strict', 'strict', 'strict'], errors: 'passed',
  calculate: (desk, settlement, maturity, discount) => {
    const days = daysToRun(desk, settlement, maturity)
    if (typeof days !== 'number') return days
    const price = 100 * (1 - discount * days / 360)
    return discount <= 0 || price < 0 ? failures.number : price
  },
})

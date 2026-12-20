import { defineFunction } from '../../values/define-function.ts'
import { oddFirst } from '../../values/odd-coupons.ts'

export const oddfprice = defineFunction({
  name: 'ODDFPRICE', takes: ['strict', 'strict', 'strict', 'strict', 'strict', 'strict', 'strict', 'strict', 'strict?'], errors: 'passed',
  calculate: (desk, settlement, maturity, issue, first, rate, yieldRate, redemption, frequency, basis) => oddFirst(desk, { settlement, maturity, issue, first, rate, yieldRate, redemption, frequency, basis }),
})

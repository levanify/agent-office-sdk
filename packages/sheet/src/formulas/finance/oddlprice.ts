import { defineFunction } from '../../values/define-function.ts'
import { oddLast } from '../../values/odd-coupons.ts'

export const oddlprice = defineFunction({
  name: 'ODDLPRICE', takes: ['strict', 'strict', 'strict', 'strict', 'strict', 'strict', 'strict', 'strict?'], errors: 'passed',
  calculate: (desk, settlement, maturity, last, rate, yieldRate, redemption, frequency, basis) => oddLast(desk, { settlement, maturity, last, rate, yieldRate, redemption, frequency, basis }),
})

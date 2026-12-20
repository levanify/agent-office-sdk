import { defineFunction } from '../../values/define-function.ts'
import { oddLast } from '../../values/odd-coupons.ts'

export const oddlyield = defineFunction({
  name: 'ODDLYIELD', takes: ['strict', 'strict', 'strict', 'strict', 'strict', 'strict', 'strict', 'strict?'], errors: 'passed',
  calculate: (desk, settlement, maturity, last, rate, price, redemption, frequency, basis) => oddLast(desk, { settlement, maturity, last, rate, price, redemption, frequency, basis }),
})

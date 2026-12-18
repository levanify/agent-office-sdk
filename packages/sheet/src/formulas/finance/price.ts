import { defineFunction } from '../../values/define-function.ts'
import { orNumberError } from '../../values/annuity.ts'
import { priceOf } from '../../values/bonds.ts'
import { couponsOf } from '../../values/coupons.ts'
import { failures } from '../../values/value.ts'

export const price = defineFunction({
  name: 'PRICE', takes: ['strict', 'strict', 'strict', 'strict', 'strict', 'strict', 'strict?'], errors: 'passed',
  calculate: (desk, settlement, maturity, rate, yearly, redemption, often, how) => {
    const coupons = couponsOf(desk, settlement, maturity, often, how)
    return 'error' in coupons ? coupons : rate < 0 || yearly < 0 || redemption <= 0 ? failures.number : orNumberError(priceOf({ rate, redemption, coupons }, yearly))
  },
})

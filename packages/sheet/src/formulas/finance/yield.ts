import { defineFunction } from '../../values/define-function.ts'
import { orNumberError } from '../../values/annuity.ts'
import { yieldOf } from '../../values/bonds.ts'
import { couponsOf } from '../../values/coupons.ts'
import { failures } from '../../values/value.ts'

export const yield_ = defineFunction({
  name: 'YIELD', takes: ['strict', 'strict', 'strict', 'strict', 'strict', 'strict', 'strict?'], errors: 'passed',
  calculate: (desk, settlement, maturity, rate, price, redemption, often, how) => {
    const coupons = couponsOf(desk, settlement, maturity, often, how)
    return 'error' in coupons ? coupons : rate < 0 || price <= 0 || redemption <= 0 ? failures.number : orNumberError(yieldOf({ rate, redemption, coupons }, price))
  },
})

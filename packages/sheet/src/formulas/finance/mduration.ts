import { defineFunction } from '../../values/define-function.ts'
import { orNumberError } from '../../values/annuity.ts'
import { durationOf } from '../../values/bonds.ts'
import { couponsOf } from '../../values/coupons.ts'
import { failures } from '../../values/value.ts'

export const mduration = defineFunction({
  name: 'MDURATION', takes: ['strict', 'strict', 'strict', 'strict', 'strict', 'strict?'], errors: 'passed',
  calculate: (desk, settlement, maturity, rate, yearly, often, how) => {
    const coupons = couponsOf(desk, settlement, maturity, often, how)
    return 'error' in coupons ? coupons : rate < 0 || yearly < 0 ? failures.number : orNumberError(durationOf(rate, yearly, coupons) / (1 + yearly / coupons.frequency))
  },
})

import { serialOn } from '../../values/calendar.ts'
import { defineFunction } from '../../values/define-function.ts'
import { couponsOf } from '../../values/coupons.ts'

export const coupdays = defineFunction({
  name: 'COUPDAYS', takes: ['strict', 'strict', 'strict', 'strict?'], errors: 'passed',
  calculate: (desk, settlement, maturity, often, how) => {
    const terms = couponsOf(desk, settlement, maturity, often, how)
    if ('error' in terms) return terms
    if (terms.basis !== 1) return terms.length
    const { previous, frequency } = terms
    return serialOn(previous.year, previous.month + 12 / frequency, previous.day) - previous.serial
  },
})

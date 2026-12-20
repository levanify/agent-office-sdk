import { defineFunction } from '../../values/define-function.ts'
import { couponsOf } from '../../values/coupons.ts'

export const coupdaysnc = defineFunction({
  name: 'COUPDAYSNC', takes: ['strict', 'strict', 'strict', 'strict?'], errors: 'passed',
  calculate: (desk, settlement, maturity, frequency, basis) => {
    const terms = couponsOf(desk, settlement, maturity, frequency, basis)
    if ('error' in terms) return terms
    return terms.basis === 0 || terms.basis === 4 ? terms.length - terms.elapsed : terms.next.serial - terms.settlement.serial
  },
})

import { defineFunction } from '../../values/define-function.ts'
import { couponsOf } from '../../values/coupons.ts'

export const coupdaybs = defineFunction({
  name: 'COUPDAYBS', takes: ['strict', 'strict', 'strict', 'strict?'], errors: 'passed',
  calculate: (desk, settlement, maturity, often, how) => { const c = couponsOf(desk, settlement, maturity, often, how); return 'error' in c ? c : c.elapsed },
})

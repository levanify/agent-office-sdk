import { defineFunction } from '../../values/define-function.ts'
import { shownDay } from '../../values/calendar.ts'
import { couponsOf } from '../../values/coupons.ts'

export const coupncd = defineFunction({
  name: 'COUPNCD', takes: ['strict', 'strict', 'strict', 'strict?'], errors: 'passed',
  calculate: (desk, settlement, maturity, often, how) => { const c = couponsOf(desk, settlement, maturity, often, how); return 'error' in c ? c : shownDay(desk, c.next.serial) },
})

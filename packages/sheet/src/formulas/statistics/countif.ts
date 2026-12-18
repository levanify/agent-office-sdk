import { defineFunction } from '../../values/define-function.ts'
import { countWhere } from '../../values/totals.ts'

export const countif = defineFunction({ name: 'COUNTIF', takes: ['range', 'value'], errors: 'swallowed', calculate: (desk, range, wanted) => countWhere(desk, [{ range, wanted }]) })

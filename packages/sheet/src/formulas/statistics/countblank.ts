import { defineFunction } from '../../values/define-function.ts'
import { countWhere } from '../../values/totals.ts'

export const countblank = defineFunction({ name: 'COUNTBLANK', takes: ['range'], errors: 'swallowed', calculate: (desk, range) => countWhere(desk, [{ range, wanted: '' }]) })

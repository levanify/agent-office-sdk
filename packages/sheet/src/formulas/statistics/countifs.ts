import { defineFunction } from '../../values/define-function.ts'
import { countWhere } from '../../values/totals.ts'

export const countifs = defineFunction({
  name: 'COUNTIFS', takes: [], again: ['range', 'value'], errors: 'swallowed',
  calculate: (desk, pairs) => countWhere(desk, pairs.map(([range, wanted]) => ({ range, wanted }))),
})

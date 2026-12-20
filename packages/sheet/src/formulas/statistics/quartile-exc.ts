import { defineFunction } from '../../values/define-function.ts'
import { quartileOf } from '../../values/ranking.ts'

export const quartileExc = defineFunction({
  name: 'QUARTILE.EXC', takes: ['values', 'number'], errors: 'passed',
  calculate: (desk, among, quarter) => quartileOf(desk, among, quarter, 'exclusive'),
})

import { defineFunction } from '../../values/define-function.ts'
import { percentileOf } from '../../values/ranking.ts'

export const percentileExc = defineFunction({
  name: 'PERCENTILE.EXC', takes: ['values', 'number'], errors: 'passed',
  calculate: (desk, among, part) => percentileOf(desk, among, part, 'exclusive'),
})

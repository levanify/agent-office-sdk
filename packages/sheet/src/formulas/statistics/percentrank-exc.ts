import { defineFunction } from '../../values/define-function.ts'
import { percentRankOf } from '../../values/ranking.ts'

export const percentrankExc = defineFunction({
  name: 'PERCENTRANK.EXC', takes: ['values', 'number', 'number?'], errors: 'passed',
  calculate: (desk, among, number, digits) => percentRankOf(desk, among, number, digits, 'exclusive'),
})

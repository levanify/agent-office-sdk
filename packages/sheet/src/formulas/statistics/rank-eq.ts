import { defineFunction } from '../../values/define-function.ts'
import { rankOf } from '../../values/ranking.ts'

export const rankEq = defineFunction({ name: 'RANK.EQ', takes: ['number', 'values', 'number?'], errors: 'passed', calculate: (desk, number, among, order = 0) => rankOf(desk, number, among, order === 0 ? 'largest' : 'smallest') })

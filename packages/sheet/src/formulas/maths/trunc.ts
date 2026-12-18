import { defineFunction } from '../../values/define-function.ts'
import { roundTo } from '../../values/rounding.ts'

export const trunc = defineFunction({ name: 'TRUNC', takes: ['number', 'number?'], errors: 'passed', calculate: (_, x, digits = 0) => roundTo(x, digits, Math.floor) })

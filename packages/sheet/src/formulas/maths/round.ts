import { defineFunction } from '../../values/define-function.ts'
import { roundTo } from '../../values/rounding.ts'

export const round = defineFunction({ name: 'ROUND', takes: ['number', 'number'], errors: 'passed', calculate: (_, x, digits) => roundTo(x, digits, Math.round) })

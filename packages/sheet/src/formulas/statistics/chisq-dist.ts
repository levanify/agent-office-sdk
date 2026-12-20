import { defineFunction } from '../../values/define-function.ts'
import { chiSquareAt } from '../../values/gamma-probability.ts'

export const chisqDist = defineFunction({
  name: 'CHISQ.DIST', takes: ['number', 'number', 'truth'], errors: 'passed',
  calculate: chiSquareAt,
})

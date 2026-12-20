import { defineFunction } from '../../values/define-function.ts'
import { chiSquareAt } from '../../values/gamma-probability.ts'

export const chidist = defineFunction({
  name: 'CHIDIST', takes: ['number', 'number'], errors: 'passed',
  calculate: (desk, x, degrees) => chiSquareAt(desk, x, degrees, 'right'),
})

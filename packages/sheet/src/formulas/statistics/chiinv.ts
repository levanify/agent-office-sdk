import { defineFunction } from '../../values/define-function.ts'
import { chiSquareQuantile } from '../../values/gamma-probability.ts'

export const chiinv = defineFunction({
  name: 'CHIINV', takes: ['number', 'number'], errors: 'passed',
  calculate: (desk, area, degrees) => chiSquareQuantile(desk, area, degrees, 'upper'),
})

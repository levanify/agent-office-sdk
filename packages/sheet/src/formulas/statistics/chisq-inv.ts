import { defineFunction } from '../../values/define-function.ts'
import { chiSquareQuantile } from '../../values/gamma-probability.ts'

export const chisqInv = defineFunction({
  name: 'CHISQ.INV', takes: ['number', 'number'], errors: 'passed',
  calculate: (desk, area, degrees) => chiSquareQuantile(desk, area, degrees, 'lower'),
})

import { defineFunction } from '../../values/define-function.ts'
import { fQuantile } from '../../values/variance-ratio.ts'

export const fInv = defineFunction({
  name: 'F.INV', takes: ['number', 'number', 'number'], errors: 'passed',
  calculate: (desk, area, first, second) => fQuantile(desk, area, first, second, false),
})

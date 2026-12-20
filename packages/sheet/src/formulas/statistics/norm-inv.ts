import { defineFunction } from '../../values/define-function.ts'
import { normalQuantile } from '../../values/normal.ts'

export const normInv = defineFunction({
  name: 'NORM.INV', takes: ['number', 'number', 'number'], errors: 'passed',
  calculate: (_, below, mean, deviation) => normalQuantile(below, mean, deviation),
})

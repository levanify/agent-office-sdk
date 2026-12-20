import { defineFunction } from '../../values/define-function.ts'
import { lognormalQuantile } from '../../values/normal.ts'

export const lognormInv = defineFunction({
  name: 'LOGNORM.INV', takes: ['number', 'number', 'number'], errors: 'passed',
  calculate: (_, below, mean, deviation) => lognormalQuantile(below, mean, deviation),
})

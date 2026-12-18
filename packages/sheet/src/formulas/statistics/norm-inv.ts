import { defineFunction } from '../../values/define-function.ts'
import { normalPoint } from '../../values/normal.ts'
import { failures } from '../../values/value.ts'

export const normInv = defineFunction({
  name: 'NORM.INV', takes: ['number', 'number', 'number'], errors: 'passed',
  calculate: (_, below, mean, deviation) => (below > 0 && below < 1 && deviation > 0 ? mean + deviation * normalPoint(below) : failures.number),
})

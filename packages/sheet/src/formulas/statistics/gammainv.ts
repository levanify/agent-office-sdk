import { defineFunction } from '../../values/define-function.ts'
import { gammaQuantile } from '../../values/gamma-probability.ts'

export const gammainv = defineFunction({
  name: 'GAMMAINV', takes: ['number', 'number', 'number'], errors: 'passed',
  calculate: gammaQuantile,
})

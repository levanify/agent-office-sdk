import { defineFunction } from '../../values/define-function.ts'
import { poissonAt } from '../../values/gamma-probability.ts'

export const poisson = defineFunction({
  name: 'POISSON', takes: ['number', 'number', 'truth'], errors: 'passed',
  calculate: poissonAt,
})

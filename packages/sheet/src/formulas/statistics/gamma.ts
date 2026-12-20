import { defineFunction } from '../../values/define-function.ts'
import { gammaAt } from '../../values/gamma.ts'

export const gamma = defineFunction({
  name: 'GAMMA', takes: ['number'], errors: 'passed',
  calculate: gammaAt,
})

import { defineFunction } from '../../values/define-function.ts'
import { preciseStep } from '../../values/whole-steps.ts'

export const ceilingPrecise = defineFunction({
  name: 'CEILING.PRECISE', takes: ['number', 'number??'], errors: 'passed',
  calculate: (_, x, step = 1) => preciseStep(x, step, 'up'),
})

import { defineFunction } from '../../values/define-function.ts'
import { preciseStep } from '../../values/whole-steps.ts'

export const isoCeiling = defineFunction({
  name: 'ISO.CEILING', takes: ['number', 'number??'], errors: 'passed',
  calculate: (_, x, step = 1) => preciseStep(x, step, 'up'),
})

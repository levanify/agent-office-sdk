import { defineFunction } from '../../values/define-function.ts'
import { preciseStep } from '../../values/whole-steps.ts'

export const floorPrecise = defineFunction({
  name: 'FLOOR.PRECISE', takes: ['number', 'number??'], errors: 'passed',
  calculate: (_, x, step = 1) => preciseStep(x, step, 'down'),
})

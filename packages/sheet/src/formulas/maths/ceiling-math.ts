import { defineFunction } from '../../values/define-function.ts'
import { stepsAbove, stepsBelow } from '../../values/whole-steps.ts'

export const ceilingMath = defineFunction({
  name: 'CEILING.MATH', takes: ['number', 'number??', 'number?'], errors: 'passed',
  calculate: (_, x, step = 1, away = 0) => { const size = Math.abs(step); return x === 0 || size === 0 ? 0 : x < 0 && away !== 0 ? stepsBelow(x, size) : stepsAbove(x, size) },
})

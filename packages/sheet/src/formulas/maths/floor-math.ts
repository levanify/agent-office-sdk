import { defineFunction } from '../../values/define-function.ts'
import { stepsAbove, stepsBelow } from '../../values/whole-steps.ts'

export const floorMath = defineFunction({
  name: 'FLOOR.MATH', takes: ['number', 'number??', 'number?'], errors: 'passed',
  calculate: (_, x, step = 1, towards = 0) => { const size = Math.abs(step); return x === 0 || size === 0 ? 0 : x < 0 && towards !== 0 ? stepsAbove(x, size) : stepsBelow(x, size) },
})

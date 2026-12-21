import { angle } from '../../values/angle.ts'
import { defineFunction } from '../../values/define-function.ts'

export const atan = defineFunction({
  name: 'ATAN', takes: ['number'], errors: 'passed',
  calculate: (_, x) => angle(1, x),
})

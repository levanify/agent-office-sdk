import { defineFunction } from '../../values/define-function.ts'
import { student } from '../../values/student.ts'

export const tDist = defineFunction({
  name: 'T.DIST', takes: ['number', 'number', 'truth'], errors: 'passed',
  calculate: (desk, t, degrees, cumulative) => student(desk, t, degrees, cumulative ? 'lower' : 'density'),
})

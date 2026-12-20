import { defineFunction } from '../../values/define-function.ts'
import { student } from '../../values/student.ts'

export const tDist2t = defineFunction({
  name: 'T.DIST.2T', takes: ['number', 'number'], errors: 'passed',
  calculate: (desk, t, degrees) => student(desk, t, degrees, 'both'),
})

import { defineFunction } from '../../values/define-function.ts'
import { student } from '../../values/student.ts'

export const tDistRt = defineFunction({
  name: 'T.DIST.RT', takes: ['number', 'number'], errors: 'passed',
  calculate: (desk, t, degrees) => student(desk, t, degrees, 'upper'),
})

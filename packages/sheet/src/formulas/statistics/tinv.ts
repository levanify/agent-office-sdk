import { defineFunction } from '../../values/define-function.ts'
import { studentQuantile } from '../../values/student.ts'

export const tinv = defineFunction({
  name: 'TINV', takes: ['number', 'number'], errors: 'passed',
  calculate: studentQuantile,
})

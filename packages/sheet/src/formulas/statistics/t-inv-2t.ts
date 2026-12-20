import { defineFunction } from '../../values/define-function.ts'
import { studentQuantile } from '../../values/student.ts'

export const tInv2t = defineFunction({
  name: 'T.INV.2T', takes: ['number', 'number'], errors: 'passed',
  calculate: studentQuantile,
})

import { defineFunction } from '../../values/define-function.ts'
import { studentLegacy } from '../../values/student.ts'

export const tdist = defineFunction({
  name: 'TDIST', takes: ['number', 'number', 'number'], errors: 'passed',
  calculate: studentLegacy,
})

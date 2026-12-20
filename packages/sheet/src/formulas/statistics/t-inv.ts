import { defineFunction } from '../../values/define-function.ts'
import { studentQuantile } from '../../values/student.ts'

export const tInv = defineFunction({
  name: 'T.INV', takes: ['number', 'number'], errors: 'passed',
  calculate: (desk, area, degrees) => studentQuantile(desk, area, degrees, true),
})

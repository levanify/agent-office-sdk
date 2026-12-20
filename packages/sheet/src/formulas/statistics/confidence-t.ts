import { defineFunction } from '../../values/define-function.ts'
import { studentConfidence } from '../../values/student.ts'

export const confidenceT = defineFunction({
  name: 'CONFIDENCE.T', takes: ['number', 'number', 'number'], errors: 'passed',
  calculate: studentConfidence,
})

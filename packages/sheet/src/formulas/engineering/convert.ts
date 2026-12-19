import { defineFunction } from '../../values/define-function.ts'
import { converted } from '../../values/measurements.ts'

export const convert = defineFunction({
  name: 'CONVERT', takes: ['number', 'text', 'text'], errors: 'passed',
  calculate: (_desk, value, from, to) => converted(value, from, to),
})

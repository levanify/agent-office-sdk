import { defineFunction } from '../../values/define-function.ts'

export const getpivotdata = defineFunction({
  name: 'GETPIVOTDATA', takes: ['text', 'range'], again: ['text', 'value'], least: 2, looks: 'elsewhere', errors: 'passed',
  calculate: (desk, measure, where, pairs) => desk.pivotValue(where, measure, pairs),
})

import { defineFunction } from '../../values/define-function.ts'
import { selections } from '../../values/selections.ts'

export const combin = defineFunction({
  name: 'COMBIN', takes: ['number', 'number'], errors: 'passed',
  calculate: (desk, number, chosen) => selections(desk, number, chosen, 'without'),
})

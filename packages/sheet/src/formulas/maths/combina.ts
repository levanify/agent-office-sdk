import { defineFunction } from '../../values/define-function.ts'
import { selections } from '../../values/selections.ts'

export const combina = defineFunction({
  name: 'COMBINA', takes: ['number', 'number'], errors: 'passed',
  calculate: (desk, number, chosen) => selections(desk, number, chosen, 'with'),
})

import { defineFunction } from '../../values/define-function.ts'

export const indirect = defineFunction({
  name: 'INDIRECT', takes: ['text', 'truth?'], gives: 'block', looks: 'elsewhere', errors: 'passed',
  calculate: (desk, address, letters = true) => desk.rangeNamed(address, letters ? 'A1' : 'R1C1'),
})

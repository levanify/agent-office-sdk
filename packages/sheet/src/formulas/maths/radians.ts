import { defineFunction } from '../../values/define-function.ts'

export const radians = defineFunction({
  name: 'RADIANS', takes: ['number'], errors: 'passed',
  calculate: (_, x) => x * (Math.PI / 180),
})

import { defineFunction } from '../../values/define-function.ts'

export const degrees = defineFunction({
  name: 'DEGREES', takes: ['number'], errors: 'passed',
  calculate: (_, x) => x * (180 / Math.PI),
})

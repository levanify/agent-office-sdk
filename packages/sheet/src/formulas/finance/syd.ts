import { defineFunction } from '../../values/define-function.ts'
import { failures } from '../../values/value.ts'

export const syd = defineFunction({
  name: 'SYD', takes: ['number', 'number', 'number', 'number'], errors: 'passed',
  calculate: (_, cost, salvage, life, period) => (salvage < 0 || life <= 0 || period <= 0 || period > life ? failures.number : (cost - salvage) * (life - period + 1) * 2 / (life * (life + 1))),
})

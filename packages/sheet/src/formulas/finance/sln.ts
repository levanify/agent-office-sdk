import { defineFunction } from '../../values/define-function.ts'
import { failures } from '../../values/value.ts'

export const sln = defineFunction({
  name: 'SLN', takes: ['number', 'number', 'number'], errors: 'passed',
  calculate: (_, cost, salvage, life) => (life === 0 ? failures.zero : (cost - salvage) / life),
})

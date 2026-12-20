import { defineFunction } from '../../values/define-function.ts'
import { lognormalAt } from '../../values/normal.ts'

export const lognormdist = defineFunction({
  name: 'LOGNORMDIST', takes: ['number', 'number', 'number'], errors: 'passed',
  calculate: (_, x, mean, deviation) => lognormalAt(x, mean, deviation, true),
})

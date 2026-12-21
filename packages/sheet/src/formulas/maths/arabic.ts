import { defineFunction } from '../../values/define-function.ts'
import { romanValue } from '../../values/roman-numerals.ts'

export const arabic = defineFunction({
  name: 'ARABIC', takes: ['text'], errors: 'passed',
  calculate: (_, text) => romanValue(text),
})

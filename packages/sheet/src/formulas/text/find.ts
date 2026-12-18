import { defineFunction } from '../../values/define-function.ts'
import { failures } from '../../values/value.ts'

export const find = defineFunction({
  name: 'FIND', takes: ['text', 'text', 'number?'], errors: 'passed',
  calculate: (_, wanted, text, from = 1) => { const start = Math.trunc(from) - 1, found = start < 0 || start > text.length ? -1 : text.indexOf(wanted, start); return found < 0 ? failures.value : found + 1 },
})

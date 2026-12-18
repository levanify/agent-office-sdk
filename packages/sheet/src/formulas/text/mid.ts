import { defineFunction } from '../../values/define-function.ts'
import { failures } from '../../values/value.ts'

export const mid = defineFunction({
  name: 'MID', takes: ['text', 'number', 'number'], errors: 'passed',
  calculate: (_, text, from, length) => { const start = Math.trunc(from) - 1; return start < 0 || length < 0 ? failures.value : text.slice(start, start + Math.trunc(length)) },
})

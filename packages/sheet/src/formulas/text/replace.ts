import { defineFunction } from '../../values/define-function.ts'
import { fitting } from '../../values/text-length.ts'
import { failures } from '../../values/value.ts'

export const replace = defineFunction({
  name: 'REPLACE', takes: ['text', 'number', 'number', 'text'], errors: 'passed',
  calculate: (_, text, from, length, next) => { const start = Math.trunc(from) - 1; return start < 0 || length < 0 ? failures.value : fitting(text.slice(0, start) + next + text.slice(start + Math.trunc(length))) },
})

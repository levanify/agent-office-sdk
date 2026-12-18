import { defineFunction } from '../../values/define-function.ts'
import { failures } from '../../values/value.ts'

export const left = defineFunction({ name: 'LEFT', takes: ['text', 'number?'], errors: 'passed', calculate: (_, text, length = 1) => (length < 0 ? failures.value : text.slice(0, Math.trunc(length))) })

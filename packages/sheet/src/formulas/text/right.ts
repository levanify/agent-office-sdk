import { defineFunction } from '../../values/define-function.ts'
import { failures } from '../../values/value.ts'

export const right = defineFunction({ name: 'RIGHT', takes: ['text', 'number?'], errors: 'passed', calculate: (_, text, length = 1) => (length < 0 ? failures.value : text.slice(Math.max(0, text.length - Math.trunc(length)))) })

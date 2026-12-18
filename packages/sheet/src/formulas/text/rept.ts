import { defineFunction } from '../../values/define-function.ts'
import { longestText } from '../../values/text-length.ts'
import { failures } from '../../values/value.ts'

export const rept = defineFunction({
  name: 'REPT', takes: ['text', 'number'], errors: 'passed',
  calculate: (_, text, times) => (times < 0 || text.length * Math.trunc(times) > longestText ? failures.value : text.repeat(Math.trunc(text === '' ? 0 : times))),
})

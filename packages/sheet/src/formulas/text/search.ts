import { defineFunction } from '../../values/define-function.ts'
import { failures } from '../../values/value.ts'
import { wildcard } from '../../values/wildcards.ts'

export const search = defineFunction({
  name: 'SEARCH', takes: ['text', 'text', 'number?'], errors: 'passed',
  calculate: (_, wanted, text, from = 1) => {
    const start = Math.trunc(from) - 1, found = start < 0 || start >= text.length ? -1 : wildcard(wanted, 'inside').search(text.slice(start))
    return found < 0 ? failures.value : start + found + 1
  },
})

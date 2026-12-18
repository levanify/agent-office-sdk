import { wildcard } from '../../values/criteria.ts'
import { defineFunction } from '../../values/define-function.ts'
import { failures } from '../../values/value.ts'

export const search = defineFunction({
  name: 'SEARCH', takes: ['text', 'text', 'number?'], errors: 'passed',
  calculate: (_, wanted, text, from = 1) => {
    const start = Math.trunc(from) - 1, found = start < 0 || start > text.length ? -1 : text.slice(start).search(wildcard(wanted, 'inside'))
    return found < 0 ? failures.value : start + found + 1
  },
})

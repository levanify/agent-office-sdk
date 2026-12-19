import { defineFunction } from '../../values/define-function.ts'
import { search, searched } from '../../values/searching.ts'

export const xmatch = defineFunction({
  name: 'XMATCH', takes: ['value', 'arrays', 'number??', 'number??'], errors: 'swallowed',
  needsExcel: ([, , matching]) => matching === 3,
  calculate: (desk, wanted, among, matching = 0, searching = 1) => {
    const from = searched(desk, among)
    if ('error' in from) return from
    const found = search(desk, from, wanted, matching, searching)
    return typeof found === 'number' ? found + 1 : found
  },
})

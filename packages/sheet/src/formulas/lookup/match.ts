import { defineFunction } from '../../values/define-function.ts'
import { findNearest, findSame, lineOf } from '../../values/finding.ts'
import { Block, Range, failed, failures } from '../../values/value.ts'

export const match = defineFunction({
  name: 'MATCH',
  takes: ['value', 'values', 'number?'],
  errors: 'swallowed',
  calculate: (desk, wanted, among, how = 1) => {
    if (!(among instanceof Range || among instanceof Block)) return failed(among) ? among : failures.missing
    if (among.rows > 1 && among.columns > 1) return failures.missing
    const line = lineOf(desk, among),
      found = how === 0 ? findSame(line, wanted) : findNearest(desk, line, wanted, how > 0 ? 'up' : 'down')
    return typeof found === 'number' ? found + 1 : found
  },
})

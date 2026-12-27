import { made } from '../../values/block-parts.ts'
import { defineFunction } from '../../values/define-function.ts'
import { failures } from '../../values/value.ts'
import { wholeCount } from '../../values/whole-count.ts'

export const sequence = defineFunction({
  name: 'SEQUENCE',
  takes: ['number??', 'number??', 'number??', 'number??'],
  least: 1,
  gives: 'block',
  errors: 'passed',
  calculate: (desk, down = 1, across = 1, start = 1, step = 1) => {
    const rows = wholeCount(down),
      columns = wholeCount(across)
    if (rows < 0 || columns < 0) return failures.value
    return rows === 0 || columns === 0
      ? failures.calculation
      : made(desk, rows, columns, (r, c) => start + (r * columns + c) * step)
  },
})

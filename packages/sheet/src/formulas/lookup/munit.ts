import { mostColumns } from '../../model/ids.ts'
import { made } from '../../values/block-parts.ts'
import { defineFunction } from '../../values/define-function.ts'
import { failures } from '../../values/value.ts'

export const munit = defineFunction({
  name: 'MUNIT', takes: ['number'], gives: 'block', errors: 'passed',
  calculate: (desk, dimension) => {
    const size = Math.trunc(dimension)
    if (size <= 0) return failures.value
    if (size > mostColumns) return failures.number
    desk.spend(size * size / 8)
    return made(desk, size, size, (row, column) => row === column ? 1 : 0)
  },
})

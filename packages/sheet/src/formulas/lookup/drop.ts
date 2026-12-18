import { part } from '../../values/block-parts.ts'
import { defineFunction } from '../../values/define-function.ts'
import { left } from '../../values/ends.ts'
import { Block, Range, failed, failures } from '../../values/value.ts'

export const drop = defineFunction({
  name: 'DROP', takes: ['arrays', 'number??', 'number??'], least: 2, gives: 'block', errors: 'swallowed',
  calculate: (desk, given, rows, columns) => {
    if (failed(given)) return given
    const from = given instanceof Range || given instanceof Block ? given : desk.block(given), down = left(from.rows, rows), right = left(from.columns, columns)
    return down.length === 0 || right.length === 0 ? failures.calculation : part(from, down.from, right.from, down.length, right.length)
  },
})

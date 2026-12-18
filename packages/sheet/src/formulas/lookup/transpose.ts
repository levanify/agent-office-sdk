import type { Scalar } from '../../model/cell.ts'
import { defineFunction } from '../../values/define-function.ts'
import { Block } from '../../values/value.ts'

export const transpose = defineFunction({
  name: 'TRANSPOSE', takes: ['array'], gives: 'block', errors: 'passed',
  calculate: (_, from) => {
    const { rows, columns, values, rest } = from.filled, turned: Scalar[] = []
    for (let c = 0; c < columns; c++) for (let r = 0; r < rows; r++) turned.push(values[r * columns + c] ?? 0)
    return new Block(from.columns, from.rows, turned, { rows: columns, columns: rows, rest: rest ?? 0 })
  },
})

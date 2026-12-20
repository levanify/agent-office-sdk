import type { Scalar } from '../../model/cell.ts'
import { mostRows } from '../../model/ids.ts'
import { defineFunction } from '../../values/define-function.ts'
import { inOneLine } from '../../values/one-line.ts'
import { Block, failures } from '../../values/value.ts'

export const flatten = defineFunction({
  name: 'FLATTEN', takes: ['array*'], least: 1, gives: 'block', errors: 'swallowed',
  calculate: (desk, arrays) => {
    const rows = arrays.reduce((count, block) => count + block.rows * block.columns, 0)
    if (rows > mostRows) return failures.number
    const values: Scalar[] = []
    for (const block of arrays) {
      const line = inOneLine(desk, block, 0, false)
      if ('error' in line) return line
      for (const value of line) values.push(value)
    }
    return new Block(rows, 1, values)
  },
})

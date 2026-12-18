import { defineFunction } from '../../values/define-function.ts'
import { matrixIn, multiplied } from '../../values/matrices.ts'
import { Block, failures } from '../../values/value.ts'

export const mmult = defineFunction({
  name: 'MMULT', takes: ['array', 'array'], gives: 'block', errors: 'passed',
  calculate: (desk, left, right) => {
    const a = matrixIn(desk, left), b = matrixIn(desk, right)
    if ('error' in a) return a
    if ('error' in b) return b
    return left.columns === right.rows ? new Block(left.rows, right.columns, multiplied(desk, a, b)) : failures.value
  },
})

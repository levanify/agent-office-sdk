import { defineFunction } from '../../values/define-function.ts'
import { inverted, matrixIn } from '../../values/matrices.ts'
import { Block, failures } from '../../values/value.ts'

export const minverse = defineFunction({
  name: 'MINVERSE', takes: ['array'], gives: 'block', errors: 'passed',
  calculate: (desk, from) => {
    const matrix = matrixIn(desk, from)
    if ('error' in matrix) return matrix
    if (from.rows !== from.columns) return failures.value
    const found = inverted(desk, matrix)
    return found === 'none' ? failures.number : found === 'unsure' ? desk.onlyExcelKnows() : new Block(from.rows, from.columns, found)
  },
})

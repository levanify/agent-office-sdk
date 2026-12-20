import { defineFunction } from '../../values/define-function.ts'
import { determinant, matrixIn } from '../../values/matrices.ts'
import { failures } from '../../values/value.ts'

export const mdeterm = defineFunction({
  name: 'MDETERM', takes: ['array'], errors: 'passed',
  calculate: (desk, from) => {
    if (from.rows !== from.columns) return failures.value
    const matrix = matrixIn(desk, from)
    return 'error' in matrix ? matrix : determinant(desk, matrix)
  },
})

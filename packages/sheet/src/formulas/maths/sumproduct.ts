import type { ErrorValue, Scalar } from '../../model/cell.ts'
import { defineFunction } from '../../values/define-function.ts'
import { failures, isFailure, type Block } from '../../values/value.ts'

export const sumproduct = defineFunction({
  name: 'SUMPRODUCT', takes: ['array*'], least: 1, errors: 'passed',
  calculate: (_, arrays) => {
    const [first] = arrays
    if (first === undefined || arrays.some((a) => a.rows !== first.rows || a.columns !== first.columns)) return failures.value
    const rows = Math.max(...arrays.map((a) => a.filled.rows)), columns = Math.max(...arrays.map((a) => a.filled.columns))
    const product = (of: (a: Block) => Scalar): number | ErrorValue => {
      let result = 1
      for (const array of arrays) { const value = of(array); if (isFailure(value)) return value; result *= typeof value === 'number' ? value : 0 }
      return result
    }
    let total = 0
    for (let r = 0; r < rows; r++) for (let c = 0; c < columns; c++) {
      const next = product((a) => a.at(r, c))
      if (typeof next !== 'number') return next
      total += next
    }
    const outside = first.rows * first.columns - rows * columns, rest = outside === 0 ? 0 : product((a) => a.filled.rest)
    return typeof rest === 'number' ? total + rest * outside : rest
  },
})

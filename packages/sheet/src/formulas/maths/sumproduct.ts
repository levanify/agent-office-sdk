import { largest } from '../../model/extremes.ts'
import type { ErrorValue } from '../../model/cell.ts'
import { defineFunction } from '../../values/define-function.ts'
import { failures, isFailure } from '../../values/value.ts'

export const sumproduct = defineFunction({
  name: 'SUMPRODUCT', takes: ['array*'], least: 1, errors: 'passed',
  calculate: (_, arrays) => {
    const [first] = arrays
    if (first === undefined || arrays.some((a) => a.rows !== first.rows || a.columns !== first.columns)) return failures.value
    const alone = first.rows === 1 && first.columns === 1, rows = largest(arrays.map((a) => a.filled.rows), 0), columns = largest(arrays.map((a) => a.filled.columns), 0)
    const product = (r: number, c: number): number | ErrorValue => {
      let result = 1
      for (let i = 0; i < arrays.length; i++) { const value = arrays[i]?.at(r, c) ?? null; if (isFailure(value)) return value; if (alone && typeof value === 'string') return failures.value; result *= typeof value === 'number' ? value : 0 }
      return result
    }
    let total = 0
    for (let r = 0; r < rows; r++) for (let c = 0; c < columns; c++) {
      const next = product(r, c)
      if (typeof next !== 'number') return next
      total += next
    }
    const outside = first.rows * first.columns - rows * columns, rest = outside === 0 ? 0 : product(rows, columns)
    return typeof rest === 'number' ? total + rest * outside : rest
  },
})

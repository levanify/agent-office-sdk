import { defineFunction } from '../../values/define-function.ts'
import { failures } from '../../values/value.ts'

export const offset = defineFunction({
  name: 'OFFSET', takes: ['range', 'number', 'number', 'number??', 'number??'], gives: 'range', looks: 'elsewhere', errors: 'passed',
  calculate: (desk, from, down, right, height = from.rows, width = from.columns) => {
    const rows = Math.trunc(height), columns = Math.trunc(width), row = from.fromRow + Math.trunc(down), column = from.fromColumn + Math.trunc(right)
    if (rows === 0 || columns === 0) return failures.reference
    const lastRow = row + rows - Math.sign(rows), lastColumn = column + columns - Math.sign(columns)
    return desk.range(from.sheet, Math.min(row, lastRow), Math.min(column, lastColumn), Math.max(row, lastRow), Math.max(column, lastColumn))
  },
})

import { columnLetters, quotedSheet } from '../../model/address.ts'
import { mostColumns, mostRows } from '../../model/ids.ts'
import { defineFunction } from '../../values/define-function.ts'
import { failures } from '../../values/value.ts'

export const address = defineFunction({
  name: 'ADDRESS', takes: ['number', 'number', 'number??', 'truth??', 'text??'], errors: 'passed',
  calculate: (desk, down, right, fixed = 1, letters = true, sheet) => {
    const row = Math.trunc(down), column = Math.trunc(right), kind = Math.trunc(fixed), rowStays = kind < 3, columnStays = kind % 2 === 1
    if (!letters && (!rowStays && (row < 1 || row === mostRows) || !columnStays && (column < 1 || column === mostColumns))) return desk.onlyExcelKnows()
    if (row < 1 || row > mostRows || column < 1 || column > mostColumns || kind < 1 || kind > 4) return failures.value
    const place = letters ? `${columnStays ? '$' : ''}${columnLetters(column)}${rowStays ? '$' : ''}${row}` : `R${rowStays ? row : `[${row}]`}C${columnStays ? column : `[${column}]`}`
    return sheet === undefined ? place : `${sheet === '' ? '' : quotedSheet(sheet)}!${place}`
  },
})

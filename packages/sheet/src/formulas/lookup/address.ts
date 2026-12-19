import { columnLetters, quotedSheet } from '../../model/address.ts'
import { mostColumns, mostRows } from '../../model/ids.ts'
import { defineFunction } from '../../values/define-function.ts'
import { failures } from '../../values/value.ts'

export const address = defineFunction({
  name: 'ADDRESS', takes: ['number', 'number', 'number??', 'truth??', 'text??'], errors: 'passed',
  calculate: (_, down, right, fixed = 1, letters = true, sheet) => {
    const row = Math.trunc(down), column = Math.trunc(right), kind = Math.trunc(fixed), rowStays = kind < 3, columnStays = kind % 2 === 1
    const valid = (value: number, fixedAxis: boolean, size: number): boolean => letters || fixedAxis ? value >= 1 && value <= size : Math.abs(value) < size
    if (kind < 1 || kind > 4 || !valid(row, rowStays, mostRows) || !valid(column, columnStays, mostColumns)) return failures.value
    const axis = (value: number, absolute: boolean): string => absolute ? String(value) : value === 0 ? '' : `[${value}]`
    const place = letters ? `${columnStays ? '$' : ''}${columnLetters(column)}${rowStays ? '$' : ''}${row}` : `R${axis(row, rowStays)}C${axis(column, columnStays)}`
    if (sheet === undefined) return place
    const simple = sheet === '' || /^\[[\w.]+\][\w.]+$/.test(sheet)
    return `${simple ? sheet : quotedSheet(sheet)}!${place}`
  },
})

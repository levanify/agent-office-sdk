import { smallest } from '../../model/extremes.ts'
import { databaseNumbers } from '../../values/database.ts'
import { defineFunction } from '../../values/define-function.ts'

export const dmin = defineFunction({
  name: 'DMIN', takes: ['array', 'value', 'array'], errors: 'swallowed',
  calculate: (desk, table, field, criteria) => {
    const numbers = databaseNumbers(desk, table, field, criteria)
    if ('error' in numbers) return numbers
    return smallest(numbers, numbers[0] ?? 0)
  },
})

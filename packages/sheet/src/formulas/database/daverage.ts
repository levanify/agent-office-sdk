import { compensatedSum } from '../../values/compensated-sum.ts'
import { failures } from '../../values/value.ts'
import { databaseNumbers } from '../../values/database.ts'
import { defineFunction } from '../../values/define-function.ts'

export const daverage = defineFunction({
  name: 'DAVERAGE', takes: ['array', 'value', 'array'], errors: 'swallowed',
  calculate: (desk, table, field, criteria) => {
    const numbers = databaseNumbers(desk, table, field, criteria)
    if ('error' in numbers) return numbers
    const n = numbers.length
    if (n === 0) return failures.zero
    const sum = compensatedSum(numbers)
    return Number.isFinite(sum) ? sum / n : compensatedSum(numbers, (value) => value / n)
  },
})

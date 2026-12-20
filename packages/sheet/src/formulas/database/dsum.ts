import { compensatedSum } from '../../values/compensated-sum.ts'
import { databaseNumbers } from '../../values/database.ts'
import { defineFunction } from '../../values/define-function.ts'

export const dsum = defineFunction({
  name: 'DSUM', takes: ['array', 'value', 'array'], errors: 'swallowed',
  calculate: (desk, table, field, criteria) => {
    const numbers = databaseNumbers(desk, table, field, criteria)
    return 'error' in numbers ? numbers : compensatedSum(numbers)
  },
})

import { deviation } from '../../values/samples.ts'
import { databaseNumbers } from '../../values/database.ts'
import { defineFunction } from '../../values/define-function.ts'

export const dstdevp = defineFunction({
  name: 'DSTDEVP', takes: ['array', 'value', 'array'], errors: 'swallowed',
  calculate: (desk, table, field, criteria) => {
    const numbers = databaseNumbers(desk, table, field, criteria)
    return deviation(numbers, 'population')
  },
})

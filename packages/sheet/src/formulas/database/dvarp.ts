import { variance } from '../../values/samples.ts'
import { databaseNumbers } from '../../values/database.ts'
import { defineFunction } from '../../values/define-function.ts'

export const dvarp = defineFunction({
  name: 'DVARP', takes: ['array', 'value', 'array'], errors: 'swallowed',
  calculate: (desk, table, field, criteria) => {
    const numbers = databaseNumbers(desk, table, field, criteria)
    return variance(numbers, 'population')
  },
})

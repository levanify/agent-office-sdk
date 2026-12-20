import { matchingRecords } from '../../values/database.ts'
import { defineFunction } from '../../values/define-function.ts'

export const dcounta = defineFunction({
  name: 'DCOUNTA', takes: ['array', 'value??', 'array'], least: 3, errors: 'swallowed',
  calculate: (desk, table, field, criteria) => {
    const records = matchingRecords(desk, table, field, criteria)
    return 'error' in records ? records : records.filter((value) => value !== null).length
  },
})

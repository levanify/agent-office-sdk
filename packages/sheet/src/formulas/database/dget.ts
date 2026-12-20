import { matchingRecords } from '../../values/database.ts'
import { defineFunction } from '../../values/define-function.ts'
import { failures } from '../../values/value.ts'

export const dget = defineFunction({
  name: 'DGET', takes: ['array', 'value', 'array'], errors: 'swallowed',
  calculate: (desk, table, field, criteria) => {
    const records = matchingRecords(desk, table, field, criteria)
    if ('error' in records) return records
    if (records.length !== 1) return records.length === 0 ? failures.value : failures.number
    return records[0] ?? 0
  },
})

import type { Scalar } from '../../model/cell.ts'
import { matchingRecords } from '../../values/database.ts'
import { defineFunction } from '../../values/define-function.ts'
import { failures } from '../../values/value.ts'

export const dget = defineFunction({
  name: 'DGET',
  takes: ['array', 'value', 'array'],
  errors: 'swallowed',
  calculate: (desk, table, field, criteria) => {
    const records = matchingRecords(desk, table, field, criteria)
    if ('error' in records) return records
    let found: Scalar = null
    for (const value of records) {
      if (value === null || value === '') continue
      if (found !== null) return failures.number
      found = value
    }
    return found ?? failures.value
  },
})

import { defineFunction } from '../../values/define-function.ts'
import { failed, failures, Range, Several } from '../../values/value.ts'

export const sheets = defineFunction({
  name: 'SHEETS', takes: ['arrays??'], errors: 'swallowed', asks: ['names', 'places'],
  calculate: (desk, value) => {
    if (value === undefined) return desk.sheetCount
    if (value instanceof Range) return 1
    if (value instanceof Several) {
      desk.spend(value.ranges.length)
      return new Set(value.ranges.map((range) => range.sheet)).size
    }
    return failed(value) ? value : failures.reference
  },
})

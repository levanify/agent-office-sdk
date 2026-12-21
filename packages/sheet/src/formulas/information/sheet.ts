import { sameWords } from '../../values/comparing.ts'
import { defineFunction } from '../../values/define-function.ts'
import { failed, failures, Range, Several } from '../../values/value.ts'

export const sheet = defineFunction({
  name: 'SHEET', takes: ['arrays??'], errors: 'swallowed', asks: ['names', 'places'],
  calculate: (desk, value) => {
    if (value === undefined) return desk.sheet + 1
    if (failed(value)) return value
    const reference = value instanceof Several ? value.ranges[0] : value
    if (reference instanceof Range) return reference.sheet + 1
    if (typeof value !== 'string') return failures.value
    for (let index = 0; index < desk.sheetCount; index++) {
      desk.spend(1)
      if (sameWords(value, desk.sheetName(index))) return index + 1
    }
    return failures.missing
  },
})

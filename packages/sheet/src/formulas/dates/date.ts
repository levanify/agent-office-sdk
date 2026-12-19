import { serialFor } from '../../values/dates.ts'
import { defineFunction } from '../../values/define-function.ts'
import { failures } from '../../values/value.ts'

const farthest = 32_767
export const date = defineFunction({
  name: 'DATE', takes: ['number', 'number', 'number'], errors: 'passed',
  calculate: (desk, year, month, day) => {
    const given = Math.trunc(year), full = given < 1900 ? given + 1900 : given
    if (given < 0 || full > 9999 || Math.abs(month) > farthest || day < -32_768) return failures.number
    return serialFor(full, month, Math.min(day, farthest), desk.date1904) ?? failures.number
  },
})

import { dayGiven } from '../../values/calendar.ts'
import { defineFunction } from '../../values/define-function.ts'
import { failures } from '../../values/value.ts'
import { daysSince, firstDays } from '../../values/weeks.ts'

export const weekday = defineFunction({
  name: 'WEEKDAY', takes: ['number', 'number?'], errors: 'passed',
  calculate: (desk, date, type = 1) => {
    const found = dayGiven(desk, date), kind = Math.trunc(type), first = firstDays.get(kind)
    if ('error' in found) return found
    return first === undefined ? failures.number : daysSince(found.serial, first) + (kind === 3 ? 0 : 1)
  },
})

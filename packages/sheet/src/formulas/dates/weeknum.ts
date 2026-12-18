import { dayGiven, serialOn } from '../../values/calendar.ts'
import { defineFunction } from '../../values/define-function.ts'
import { failures } from '../../values/value.ts'
import { daysSince, firstDays, isoWeek } from '../../values/weeks.ts'

export const weeknum = defineFunction({
  name: 'WEEKNUM', takes: ['strict', 'strict?'], errors: 'passed',
  calculate: (desk, date, type = 1) => {
    const found = dayGiven(desk, date), kind = Math.trunc(type), first = kind === 3 ? undefined : firstDays.get(kind)
    if ('error' in found) return found
    if (kind === 21) return isoWeek(found.serial)
    if (first === undefined) return failures.number
    const newYear = serialOn(found.year, 1, 1)
    return Math.floor((found.serial - newYear + daysSince(newYear, first)) / 7) + 1
  },
})

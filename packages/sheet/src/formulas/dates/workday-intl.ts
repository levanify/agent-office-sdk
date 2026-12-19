import { dayGiven, shownDay } from '../../values/calendar.ts'
import { defineFunction } from '../../values/define-function.ts'
import { failures } from '../../values/value.ts'
import { WorkWeek, holidaysIn, restDaysFrom } from '../../values/workdays.ts'

export const workdayIntl = defineFunction({
  name: 'WORKDAY.INTL', takes: ['strict', 'strict', 'value??', 'values??'], errors: 'passed',
  calculate: (desk, start, days, weekend, holidays) => {
    const from = dayGiven(desk, start), rest = restDaysFrom(weekend), off = holidaysIn(desk, holidays)
    if ('error' in from) return from
    if ('error' in rest) return rest
    if ('error' in off) return off
    return rest.every((r) => r) ? failures.value : shownDay(desk, new WorkWeek(rest, off).after(from.serial, Math.floor(days)))
  },
})

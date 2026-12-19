import { dayGiven, shownDay } from '../../values/calendar.ts'
import { defineFunction } from '../../values/define-function.ts'
import { WorkWeek, holidaysIn, weekend } from '../../values/workdays.ts'

export const workday = defineFunction({
  name: 'WORKDAY', takes: ['strict', 'strict', 'values??'], errors: 'passed',
  calculate: (desk, start, days, holidays) => {
    const from = dayGiven(desk, start), off = holidaysIn(desk, holidays)
    return 'error' in from ? from : 'error' in off ? off : shownDay(desk, new WorkWeek(weekend(), off).after(from.serial, Math.floor(days)))
  },
})

import { dayGiven } from '../../values/calendar.ts'
import { defineFunction } from '../../values/define-function.ts'
import { WorkWeek, holidaysIn, weekend } from '../../values/workdays.ts'

export const networkdays = defineFunction({
  name: 'NETWORKDAYS', takes: ['strict', 'strict', 'values??'], errors: 'passed',
  calculate: (desk, start, end, holidays) => {
    const from = dayGiven(desk, start), to = dayGiven(desk, end), off = holidaysIn(desk, holidays)
    return 'error' in from ? from : 'error' in to ? to : 'error' in off ? off : new WorkWeek(weekend(), off).count(from.serial, to.serial)
  },
})

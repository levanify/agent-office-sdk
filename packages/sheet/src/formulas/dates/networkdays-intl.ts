import { dayGiven } from '../../values/calendar.ts'
import { defineFunction } from '../../values/define-function.ts'
import { WorkWeek, holidaysIn, restDaysFrom } from '../../values/workdays.ts'

export const networkdaysIntl = defineFunction({
  name: 'NETWORKDAYS.INTL', takes: ['strict', 'strict', 'value??', 'values??'], errors: 'passed',
  calculate: (desk, start, end, weekend, holidays) => {
    const from = dayGiven(desk, start), to = dayGiven(desk, end), rest = restDaysFrom(weekend), off = holidaysIn(desk, holidays)
    return 'error' in from ? from : 'error' in to ? to : 'error' in rest ? rest : 'error' in off ? off : new WorkWeek(rest, off).count(from.serial, to.serial)
  },
})

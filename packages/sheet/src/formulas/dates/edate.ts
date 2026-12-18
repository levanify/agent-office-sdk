import { dayGiven, monthsLater, shownDay } from '../../values/calendar.ts'
import { defineFunction } from '../../values/define-function.ts'

export const edate = defineFunction({
  name: 'EDATE', takes: ['strict', 'strict'], errors: 'passed',
  calculate: (desk, start, months) => { const from = dayGiven(desk, start); return 'error' in from ? from : shownDay(desk, monthsLater(from, Math.trunc(months), from.day)) },
})

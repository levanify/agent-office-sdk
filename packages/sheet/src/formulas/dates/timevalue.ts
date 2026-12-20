import { dayOf } from '../../values/dates.ts'
import { defineFunction } from '../../values/define-function.ts'
import { clockIn } from '../../values/typed-number.ts'
import { failures } from '../../values/value.ts'

export const timevalue = defineFunction({
  name: 'TIMEVALUE', takes: ['text'], errors: 'passed', asks: ['day'],
  calculate: (desk, text) => clockIn(text.trim(), dayOf(desk.today, desk.date1904)?.year) ?? failures.value,
})

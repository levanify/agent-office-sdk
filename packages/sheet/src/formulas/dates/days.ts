import { dayGiven } from '../../values/calendar.ts'
import { defineFunction } from '../../values/define-function.ts'

export const days = defineFunction({
  name: 'DAYS', takes: ['number', 'number'], errors: 'passed',
  calculate: (desk, end, start) => { const to = dayGiven(desk, end), from = dayGiven(desk, start); return 'error' in to ? to : 'error' in from ? from : to.serial - from.serial },
})

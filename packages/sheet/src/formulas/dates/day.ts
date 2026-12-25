import { dayGiven } from '../../values/calendar.ts'
import { defineFunction } from '../../values/define-function.ts'
import { dateSaid } from '../../values/yearless-date.ts'

export const day = defineFunction({
  name: 'DAY',
  takes: ['value'],
  errors: 'passed',
  calculate: (desk, said) => {
    const date = dateSaid(desk, said)
    if (typeof date !== 'number') return date
    const found = dayGiven(desk, date)
    return 'error' in found ? found : found.day
  },
})

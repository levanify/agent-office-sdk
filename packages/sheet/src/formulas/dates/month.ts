import { dayOf } from '../../values/dates.ts'
import { defineFunction } from '../../values/define-function.ts'
import { failures } from '../../values/value.ts'
import { dateSaid } from '../../values/yearless-date.ts'

export const month = defineFunction({
  name: 'MONTH',
  takes: ['value'],
  errors: 'passed',
  calculate: (desk, said) => {
    const date = dateSaid(desk, said)
    return typeof date === 'number' ? (dayOf(date, desk.date1904)?.month ?? failures.number) : date
  },
})

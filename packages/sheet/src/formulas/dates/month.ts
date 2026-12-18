import { dayOf } from '../../values/dates.ts'
import { defineFunction } from '../../values/define-function.ts'
import { failures } from '../../values/value.ts'

export const month = defineFunction({ name: 'MONTH', takes: ['number'], errors: 'passed', calculate: (desk, date) => dayOf(date, desk.date1904)?.month ?? failures.number })

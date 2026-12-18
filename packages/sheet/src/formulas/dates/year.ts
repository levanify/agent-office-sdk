import { dayOf } from '../../values/dates.ts'
import { defineFunction } from '../../values/define-function.ts'
import { failures } from '../../values/value.ts'

export const year = defineFunction({ name: 'YEAR', takes: ['number'], errors: 'passed', calculate: (desk, date) => dayOf(date, desk.date1904)?.year ?? failures.number })

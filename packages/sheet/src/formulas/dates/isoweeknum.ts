import { dayGiven } from '../../values/calendar.ts'
import { defineFunction } from '../../values/define-function.ts'
import { isoWeek } from '../../values/weeks.ts'

export const isoweeknum = defineFunction({ name: 'ISOWEEKNUM', takes: ['number'], errors: 'passed', calculate: (desk, date) => { const found = dayGiven(desk, date); return 'error' in found ? found : isoWeek(found.serial) } })

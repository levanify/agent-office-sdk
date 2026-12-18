import { dayGiven } from '../../values/calendar.ts'
import { defineFunction } from '../../values/define-function.ts'

export const day = defineFunction({ name: 'DAY', takes: ['number'], errors: 'passed', calculate: (desk, date) => { const found = dayGiven(desk, date); return 'error' in found ? found : found.day } })

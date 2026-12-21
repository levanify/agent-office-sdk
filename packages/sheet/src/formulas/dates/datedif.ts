import { dayGiven, monthLength, serialOn } from '../../values/calendar.ts'
import { defineFunction } from '../../values/define-function.ts'
import { failures } from '../../values/value.ts'

export const datedif = defineFunction({
  name: 'DATEDIF',
  takes: ['number', 'number', 'text'],
  errors: 'passed',
  calculate: (desk, start, end, unit) => {
    const from = dayGiven(desk, start),
      to = dayGiven(desk, end)
    if ('error' in from) return from
    if ('error' in to) return to
    if (from.serial > to.serial) return failures.number
    const months = (to.year - from.year) * 12 + to.month - from.month - (to.day < from.day ? 1 : 0)
    switch (unit.toLowerCase()) {
      case 'd':
        return to.serial - from.serial
      case 'm':
        return months
      case 'y':
        return Math.floor(months / 12)
      case 'ym':
        return months % 12
      case 'md':
        return to.day >= from.day ? to.day - from.day : to.serial - serialOn(to.year, to.month - 1, from.day)
      case 'yd': {
        const borrowed = to.day < from.day ? monthLength(to.year, to.month - 1) : 0
        return serialOn(from.year, from.month + (months % 12), to.day + borrowed) - from.serial
      }
      default:
        return failures.number
    }
  },
})

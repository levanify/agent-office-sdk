import { defineFunction } from '../../values/define-function.ts'
import { roundHalf } from '../../values/rounding.ts'
import { failures } from '../../values/value.ts'
import { power } from '@office/core'

export const db = defineFunction({
  name: 'DB', takes: ['number', 'number', 'number', 'number', 'number?'], errors: 'passed',
  calculate: (_, cost, salvage, life, period, months = 12) => {
    const inFirst = Math.trunc(months), years = Math.trunc(life), year = Math.trunc(period), last = years + (inFirst < 12 ? 1 : 0)
    if (cost < 0 || salvage < 0 || life <= 0 || period <= 0 || year > last || inFirst < 1 || inFirst > 12) return failures.number
    if (cost === 0) return 0
    const rate = roundHalf(1 - power(salvage / cost, 1 / life), 3), first = cost * rate * inFirst / 12
    if (year <= 1) return first
    const part = (cost - first) * power(1 - rate, year - 2) * rate
    return year > years ? part * (12 - inFirst) / 12 : part
  },
})

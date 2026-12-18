import { defineFunction } from '../../values/define-function.ts'
import { roundTo } from '../../values/rounding.ts'
import { ascending, numbersIn } from '../../values/samples.ts'
import { failures } from '../../values/value.ts'

export const percentrank = defineFunction({
  name: 'PERCENTRANK', takes: ['values', 'number', 'number?'], errors: 'passed',
  calculate: (desk, among, number, digits = 3) => {
    const found = numbersIn(desk, [among])
    if ('error' in found) return found
    const sorted = ascending(found), above = sorted.findIndex((n) => n >= number), high = sorted[above], low = sorted[above - 1]
    if (digits < 1 || sorted.length === 0) return failures.number
    if (high === undefined || high > number && low === undefined) return failures.missing
    if (sorted.length === 1) return 1
    const place = high === number || low === undefined ? above : above - 1 + (number - low) / (high - low)
    return roundTo(place / (sorted.length - 1), digits, Math.floor)
  },
})

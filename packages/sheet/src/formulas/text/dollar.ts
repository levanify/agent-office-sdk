import { formatNumber } from '@office/draw'
import { defineFunction } from '../../values/define-function.ts'
import { roundHalf } from '../../values/rounding.ts'
import { failures } from '../../values/value.ts'

const mostDigits = 127
export const dollar = defineFunction({
  name: 'DOLLAR', takes: ['number', 'number??'], errors: 'passed',
  calculate: (_, x, given = 2) => {
    const digits = Math.trunc(given), places = `$#,##0${digits > 0 ? `.${'0'.repeat(digits)}` : ''}`
    return digits > mostDigits ? failures.value : formatNumber(roundHalf(x, digits), `${places};(${places})`).text
  },
})

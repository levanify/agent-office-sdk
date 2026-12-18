import { formatNumber } from '@office/draw'
import { defineFunction } from '../../values/define-function.ts'
import { roundHalf } from '../../values/rounding.ts'
import { failures } from '../../values/value.ts'

const mostDigits = 127
export const fixed = defineFunction({
  name: 'FIXED', takes: ['number', 'number??', 'truth?'], errors: 'passed',
  calculate: (_, x, given = 2, plain = false) => {
    const digits = Math.trunc(given)
    return digits > mostDigits ? failures.value : formatNumber(roundHalf(x, digits), `${plain ? '0' : '#,##0'}${digits > 0 ? `.${'0'.repeat(digits)}` : ''}`).text
  },
})

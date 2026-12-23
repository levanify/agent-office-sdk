import { formatNumber } from '@office/draw'
import { defineFunction } from '../../values/define-function.ts'
import { roundHalf } from '../../values/rounding.ts'
import { failures } from '../../values/value.ts'

const mostDigits = 127
export const dollar = defineFunction({
  name: 'DOLLAR',
  takes: ['number', 'number??'],
  errors: 'passed',
  asks: ['currency region'],
  calculate: (desk, x, given = 2) => {
    const digits = Math.trunc(given)
    if (digits > mostDigits) return failures.value
    const pounds = desk.currencyRegion() === 'GB'
    const places = `${pounds ? '"£"' : '$'}#,##0${digits > 0 ? `.${'0'.repeat(digits)}` : ''}`
    return formatNumber(given < 0 ? roundHalf(x, digits) : x, pounds ? `${places};-${places}` : `${places};(${places})`)
      .text
  },
})

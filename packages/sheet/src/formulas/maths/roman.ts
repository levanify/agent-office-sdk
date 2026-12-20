import { defineFunction } from '../../values/define-function.ts'
import { toNumber } from '../../values/reading.ts'
import { romanText } from '../../values/roman-numerals.ts'

export const roman = defineFunction({
  name: 'ROMAN', takes: ['number', 'value??'], errors: 'passed',
  calculate: (desk, number, form = 0) => {
    const style = typeof form === 'boolean' ? (form ? 0 : 4) : toNumber(form, desk.date1904)
    return typeof style === 'number' ? romanText(number, style) : style
  },
})

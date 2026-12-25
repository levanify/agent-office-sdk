import { formatNumber } from '@office/draw'
import { defineFunction } from '../../values/define-function.ts'
import { usualLength } from '../../values/long-text.ts'
import { fitting } from '../../values/text-length.ts'
import { toText } from '../../values/reading.ts'
import { numberIn } from '../../values/typed-number.ts'
import { failures, isFailure } from '../../values/value.ts'

export const text = defineFunction({
  name: 'TEXT',
  takes: ['value', 'text'],
  errors: 'passed',
  calculate: (desk, value, format) => {
    if (isFailure(value)) return value
    const parsed = typeof value === 'string' ? (numberIn(value, { date1904: desk.date1904 }) ?? value) : (value ?? 0)
    if (format === '') return typeof parsed === 'number' ? '' : toText(parsed)
    if (format.length > usualLength) desk.spend(format.length)
    const shown = formatNumber(parsed, format, { date1904: desk.date1904, hideRoundedMinus: true })
    return shown.impossible ? failures.value : fitting(shown.text)
  },
})

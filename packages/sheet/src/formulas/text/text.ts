import { formatNumber } from '@office/draw'
import { defineFunction } from '../../values/define-function.ts'
import { fitting } from '../../values/text-length.ts'
import { toText } from '../../values/reading.ts'
import { numberIn } from '../../values/typed-number.ts'
import { failures, isFailure } from '../../values/value.ts'

export const text = defineFunction({
  name: 'TEXT', takes: ['value', 'text'], errors: 'passed',
  calculate: (desk, value, format) => {
    if (isFailure(value)) return value
    const parsed = typeof value === 'string' ? numberIn(value, { date1904: desk.date1904 }) ?? value : value ?? 0
    if (format === '') return typeof parsed === 'number' ? '' : toText(parsed)
    const shown = formatNumber(parsed, format, { date1904: desk.date1904 })
    if (format === '@' && typeof value === 'number' && shown.text !== toText(value)) return desk.onlyExcelKnows()
    return shown.impossible ? failures.value : fitting(shown.text)
  },
})

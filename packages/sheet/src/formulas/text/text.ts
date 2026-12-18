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
    if (format === '') return typeof value === 'string' && value !== '' ? desk.onlyExcelKnows() : ''
    const shown = formatNumber(typeof value === 'string' ? numberIn(value, { date1904: desk.date1904 }) ?? value : value ?? 0, format, { date1904: desk.date1904 })
    if (format === '@' && typeof value === 'number' && shown.text !== toText(value)) return desk.onlyExcelKnows()
    return shown.impossible ? failures.value : fitting(shown.text)
  },
})

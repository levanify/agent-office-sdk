import { defineFunction } from '../../values/define-function.ts'
import { numberIn } from '../../values/typed-number.ts'
import { dayOf } from '../../values/dates.ts'
import { failures, isFailure } from '../../values/value.ts'

const withoutYear = /^\s*(\d{1,2}[/-]\d{1,2}|\d{1,2}[- ]?[a-z]{3,9}|[a-z]{3,9}[- ]\d{1,2})(\s+\d.*)?$/i
export const value = defineFunction({
  name: 'VALUE',
  takes: ['value'],
  errors: 'passed',
  asks: ['day', 'currency region'],
  calculate: (desk, given) => {
    if (typeof given === 'number' || isFailure(given)) return given
    if (typeof given !== 'string') return given === null ? 0 : failures.value
    const settings = { date1904: desk.date1904, currencyRegion: desk.currencyRegion() }
    return (
      numberIn(given, settings) ??
      (withoutYear.test(given)
        ? numberIn(given, { ...settings, year: dayOf(desk.today, desk.date1904)?.year })
        : undefined) ??
      failures.value
    )
  },
})

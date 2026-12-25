import type { ErrorValue, Scalar } from '../model/cell.ts'
import type { Desk } from './desk.ts'
import { toNumber } from './reading.ts'
import { momentIn } from './typed-number.ts'

const someLeapYear = 2000
export function dateSaid(desk: Desk, value: Scalar): number | ErrorValue {
  const { date1904 } = desk
  if (typeof value === 'string') {
    const text = value.trim(),
      withoutYear =
        momentIn(text, { date1904 }) === undefined ? momentIn(text, { date1904, year: someLeapYear }) : undefined
    if (withoutYear !== undefined) return withoutYear
  }
  return toNumber(value, date1904, typeof value === 'string' ? desk.currencyRegion() : 'US')
}

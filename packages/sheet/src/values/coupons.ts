import type { ErrorValue } from '../model/cell.ts'
import { dayFrom, dayGiven, isLastOfMonth, monthsLater, type Day } from './calendar.ts'
import { basisFrom, daysBetween, type Basis } from './day-count.ts'
import type { Desk } from './desk.ts'
import { failures } from './value.ts'

export type Frequency = 1 | 2 | 4
export const frequencyFrom = (said: number): Frequency | undefined => ([1, 2, 4] as const).find((f) => f === Math.trunc(said))
export interface CouponTerms { readonly settlement: Day; readonly maturity: Day; readonly frequency: Frequency; readonly basis: Basis }
export interface Coupons extends CouponTerms { readonly previous: Day; readonly next: Day; readonly count: number; readonly length: number; readonly elapsed: number }

export const couponFrom = (anchor: Day, months: number): Day | undefined => {
  const serial = monthsLater(anchor, months, isLastOfMonth(anchor) ? 'last' : anchor.day)
  return serial === undefined ? undefined : dayFrom(serial)
}
export const periodLength = (previous: Day, next: Day, frequency: Frequency, basis: Basis): number => (basis === 1 ? next.serial - previous.serial : (basis === 3 ? 365 : 360) / frequency)
export function couponsOf(desk: Desk, settled: number, matures: number, often: number, how: number | undefined): Coupons | ErrorValue {
  const settlement = dayGiven(desk, settled), maturity = dayGiven(desk, matures), frequency = frequencyFrom(often), basis = basisFrom(how)
  if ('error' in settlement) return settlement
  if ('error' in maturity) return maturity
  if (frequency === undefined || basis === undefined || settlement.serial >= maturity.serial) return failures.number
  const months = 12 / frequency, apart = (maturity.year - settlement.year) * 12 + maturity.month - settlement.month, fewest = Math.max(1, Math.floor(apart / months))
  const atFewest = couponFrom(maturity, -fewest * months), count = atFewest !== undefined && atFewest.serial <= settlement.serial ? fewest : fewest + 1
  const previous = count === fewest ? atFewest : couponFrom(maturity, -count * months), next = couponFrom(maturity, (1 - count) * months)
  if (previous === undefined || next === undefined) return failures.number
  return { settlement, maturity, frequency, basis, previous, next, count, length: periodLength(previous, next, frequency, basis), elapsed: daysBetween(previous, settlement, basis) }
}

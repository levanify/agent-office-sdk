import { dayGiven } from './calendar.ts'
import { basisFrom, yearFraction } from './day-count.ts'
import type { Desk } from './desk.ts'
import { failures } from './value.ts'

export function firstDepreciation(desk: Desk, cost: number, purchased: number, first: number, salvage: number, period: number, rate: number, how: number | undefined) {
  const start = dayGiven(desk, purchased), end = dayGiven(desk, first), basis = basisFrom(how)
  if ('error' in start) return start
  if ('error' in end) return end
  if (basis === undefined || basis === 2 || start.serial > end.serial || cost < 0 || salvage < 0 || salvage > cost || period < 0 || rate <= 0) return failures.number
  return { years: yearFraction(start, end, basis), index: Math.trunc(period) }
}

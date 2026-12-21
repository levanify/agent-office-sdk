import { dayGiven } from './calendar.ts'
import { basisFrom, daysBetween, yearFraction, yearLength } from './day-count.ts'
import type { Desk } from './desk.ts'
import { failures } from './value.ts'

export function investmentTerm(desk: Desk, start: number, end: number, how: number | undefined) {
  const from = dayGiven(desk, start), to = dayGiven(desk, end), basis = basisFrom(how)
  if ('error' in from) return from
  if ('error' in to) return to
  if (basis === undefined || from.serial >= to.serial) return failures.number
  return yearFraction(from, to, basis)
}

export function maturityAmounts(desk: Desk, settlement: number, maturity: number, issue: number, rate: number, how: number | undefined) {
  const bought = dayGiven(desk, settlement), paid = dayGiven(desk, maturity), issued = dayGiven(desk, issue), basis = basisFrom(how)
  if ('error' in bought) return bought
  if ('error' in paid) return paid
  if ('error' in issued) return issued
  if (basis === undefined || issued.serial >= bought.serial || bought.serial >= paid.serial || rate < 0) return failures.number
  const year = yearLength(issued, bought, basis), held = daysBetween(issued, bought, basis), total = daysBetween(issued, paid, basis)
  if (total <= held) return failures.number
  return { term: (total - held) / year, accrued: 100 * rate * held / year, redemption: 100 * (1 + rate * total / year) }
}

import { dayGiven } from './calendar.ts'
import { basisFrom, yearFraction } from './day-count.ts'
import type { Desk } from './desk.ts'
import { failures } from './value.ts'

export function investmentTerm(desk: Desk, start: number, end: number, how: number | undefined) {
  const from = dayGiven(desk, start), to = dayGiven(desk, end), basis = basisFrom(how)
  if ('error' in from) return from
  if ('error' in to) return to
  if (basis === undefined || from.serial >= to.serial) return failures.number
  return yearFraction(from, to, basis)
}

export function maturityAmounts(desk: Desk, settlement: number, maturity: number, issue: number, rate: number, basis: number | undefined) {
  const term = investmentTerm(desk, settlement, maturity, basis)
  if (typeof term !== 'number') return term
  const held = investmentTerm(desk, issue, settlement, basis)
  if (typeof held !== 'number') return held
  const total = investmentTerm(desk, issue, maturity, basis)
  if (typeof total !== 'number') return total
  if (term === 0 || rate < 0) return failures.number
  return { term, accrued: 100 * rate * held, redemption: 100 * (1 + rate * total) }
}

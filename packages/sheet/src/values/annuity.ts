import { exponent, logarithm, power } from '@office/core'
import type { Desk } from './desk.ts'
import { failures } from './value.ts'
import type { ErrorValue } from '../model/cell.ts'

export interface Annuity {
  readonly rate: number
  readonly periods: number
  readonly present: number
  readonly future: number
  readonly atStart: number
}
export const orNumberError = (n: number): number | ErrorValue => (Number.isFinite(n) ? n : failures.number)
const small = 0.01
const stretched = (payment: number, rate: number, atStart: number): number =>
  atStart === 0 ? payment : payment * (1 + rate)

function growthLessOne(rate: number, periods: number): number {
  const base = 1 + rate,
    grown = power(base, periods),
    exact = (base === 1 ? rate : (logarithm(base) * rate) / (base - 1)) * periods
  if (Math.abs(exact) > small) return grown - 1
  const e = exponent(exact)
  return e === 1 ? exact : ((e - 1) * exact) / logarithm(e)
}
export function futureOf(rate: number, periods: number, payment: number, present: number, atStart: number): number {
  if (rate === 0) return -(present + payment * periods)
  return -(
    present * power(1 + rate, periods) +
    (stretched(payment, rate, atStart) * growthLessOne(rate, periods)) / rate
  )
}
function cashAmount(left: number, right: number, calculate: (left: number, right: number) => number): number {
  const result = calculate(left, right)
  if (Number.isFinite(result)) return result
  const scale = Math.max(Math.abs(left), Math.abs(right))
  return calculate(left / scale, right / scale) * scale
}
export function presentOf(rate: number, periods: number, payment: number, future: number, atStart: number): number {
  return cashAmount(payment, future, (each, final) =>
    rate === 0
      ? -(final + each * periods)
      : (stretched(each, rate, atStart) * growthLessOne(rate, -periods)) / rate - final * power(1 + rate, -periods),
  )
}
export function paymentOf({ rate, periods, present, future, atStart }: Annuity): number {
  return cashAmount(present, future, (initial, final) => {
    if (rate === 0) return -(initial + final) / periods
    const each =
      rate > 0
        ? ((initial + final * power(1 + rate, -periods)) * rate) / growthLessOne(rate, -periods)
        : (-(initial * power(1 + rate, periods) + final) * rate) / growthLessOne(rate, periods)
    return atStart === 0 ? each : each / (1 + rate)
  })
}
export function interestIn(period: number, annuity: Annuity): number {
  const { rate, periods, present, future, atStart } = annuity
  if (atStart !== 0 && period === 1) return 0
  const payment = paymentOf(annuity),
    owed =
      (rate > 0
        ? -presentOf(rate, periods - period + 1, payment, future, atStart)
        : futureOf(rate, period - 1, payment, present, atStart)) * rate
  return atStart === 0 ? owed : owed / (1 + rate)
}
export function principalIn(period: number, annuity: Annuity): number {
  const { rate, periods, present, future, atStart } = annuity
  if (rate === 0 || (atStart !== 0 && period === 1)) return paymentOf(annuity)
  const before = period - (atStart === 0 ? 1 : 2)
  return rate > 0
    ? ((present + future) * rate * power(1 + rate, before - periods)) / growthLessOne(rate, -periods)
    : (-(present + future) * rate * power(1 + rate, before)) / growthLessOne(rate, periods)
}
export const isPeriodOf = (period: number, { rate, periods }: Annuity): boolean =>
  rate > -1 && period >= 1 && period < periods + 1

export interface Instalments {
  readonly rate: number
  readonly periods: number
  readonly present: number
  readonly from: number
  readonly to: number
  readonly atStart: number
}
export function sumOfInstalments(desk: Desk, asked: Instalments, part: 'interest' | 'principal'): number | ErrorValue {
  const { rate, periods, present, from, to, atStart } = asked
  if (
    rate <= 0 ||
    periods <= 0 ||
    present <= 0 ||
    from < 1 ||
    to < from ||
    to > periods ||
    (atStart !== 0 && atStart !== 1)
  )
    return failures.number
  const annuity = { rate, periods, present, future: 0, atStart },
    partIn = part === 'interest' ? interestIn : principalIn
  let sum = 0
  desk.spend(to - from)
  for (let period = Math.ceil(from); period <= to; period++) sum += partIn(period, annuity)
  return orNumberError(sum)
}

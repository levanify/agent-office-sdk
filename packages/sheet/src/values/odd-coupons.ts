import { power } from '@office/core'
import { orNumberError } from './annuity.ts'
import { dayGiven, type Day } from './calendar.ts'
import { couponFrom, couponsOf, periodLength, type Frequency } from './coupons.ts'
import { daysBetween, type Basis } from './day-count.ts'
import type { Desk } from './desk.ts'
import { failures } from './value.ts'

interface Security {
  readonly settlement: number
  readonly maturity: number
  readonly rate: number
  readonly redemption: number
  readonly frequency: number
  readonly basis: number | undefined
}
interface Quote { readonly price: number }
interface Yield { readonly yieldRate: number }

function fractions(desk: Desk, anchor: Day, from: Day, settlement: Day, to: Day, frequency: Frequency, basis: Basis, direction: 1 | -1) {
  const step = direction * 12 / frequency
  let start = anchor, accrued = 0, remaining = 0, total = 0
  for (let i = 1; ; i++) {
    desk.spend(1)
    const next = couponFrom(anchor, i * step)
    if (next === undefined) return undefined
    const left = direction === 1 ? start : next, right = direction === 1 ? next : start
    const length = periodLength(left, right, frequency, basis)
    const low = left.serial < from.serial ? from : left, high = right.serial > to.serial ? to : right
    const whole = low.serial === left.serial && high.serial === right.serial
    const longFirst = direction === -1 && (i > 1 || from.serial < left.serial)
    total += whole ? 1 : daysBetween(low, high, basis) / length
    if (low.serial < settlement.serial) {
      const until = high.serial > settlement.serial ? settlement : high
      accrued += direction === 1 && whole && until.serial === right.serial ? 1 : daysBetween(low, until, basis) / length
    }
    if (high.serial > settlement.serial) {
      if (left.serial > settlement.serial && whole) remaining += 1
      else if (longFirst) remaining += (daysBetween(left, right, basis) - daysBetween(left, settlement, basis)) / length
      else remaining += daysBetween(low.serial < settlement.serial ? settlement : low, high, basis) / length
    }
    if (direction === 1 ? next.serial >= to.serial : next.serial <= from.serial) return { accrued, remaining, total }
    start = next
  }
}

export function oddLast(desk: Desk, terms: Security & { readonly last: number } & (Quote | Yield)) {
  const { settlement, maturity, rate, redemption, frequency, basis } = terms
  const coupons = couponsOf(desk, settlement, maturity, frequency, basis), last = dayGiven(desk, terms.last)
  if ('error' in coupons) return coupons
  if ('error' in last) return last
  if (last.serial >= coupons.settlement.serial || rate < 0 || redemption <= 0) return failures.number
  const parts = fractions(desk, last, last, coupons.settlement, coupons.maturity, coupons.frequency, coupons.basis, 1)
  if (parts === undefined || parts.remaining <= 0) return failures.number
  const coupon = rate * 100 / coupons.frequency, accrued = coupon * parts.accrued, end = redemption + coupon * parts.total, years = parts.remaining / coupons.frequency
  if ('price' in terms) return terms.price <= 0 ? failures.number : orNumberError((end / (terms.price + accrued) - 1) / years)
  return terms.yieldRate < 0 ? failures.number : orNumberError(end / (1 + terms.yieldRate * years) - accrued)
}

export function oddFirst(desk: Desk, terms: Security & { readonly issue: number; readonly first: number } & (Quote | Yield)) {
  const { settlement, maturity, issue, first, rate, redemption, frequency, basis } = terms
  const schedule = couponsOf(desk, first, maturity, frequency, basis), issued = dayGiven(desk, issue), bought = dayGiven(desk, settlement)
  if ('error' in schedule) return schedule
  if ('error' in issued) return issued
  if ('error' in bought) return bought
  if (issued.serial >= bought.serial || bought.serial >= schedule.settlement.serial || schedule.previous.serial !== schedule.settlement.serial || rate < 0 || redemption <= 0) return failures.number
  const parts = fractions(desk, schedule.settlement, issued, bought, schedule.settlement, schedule.frequency, schedule.basis, -1)
  if (parts === undefined || parts.remaining <= 0) return failures.number
  const coupon = rate * 100 / schedule.frequency, accrued = coupon * parts.accrued, firstPaid = coupon * parts.total
  const priceAt = (yearly: number): number => {
    desk.spend(1)
    const periodic = yearly / schedule.frequency, growth = 1 + periodic
    const factor = power(growth, -schedule.count)
    const income = periodic === 0 ? schedule.count : (1 - factor) / periodic
    return (firstPaid + redemption * factor + coupon * income) / power(growth, parts.remaining) - accrued
  }
  if ('yieldRate' in terms) return terms.yieldRate < 0 ? failures.number : orNumberError(priceAt(terms.yieldRate))
  const top = priceAt(0)
  if (terms.price <= 0 || terms.price > top) return failures.number
  if (terms.price === top) return 0
  let low = 0, high = 1
  while (priceAt(high) > terms.price) {
    high *= 2
    if (!Number.isFinite(high)) return failures.number
  }
  for (let i = 0; i < 80; i++) {
    const mid = low + (high - low) / 2, price = priceAt(mid)
    if (Math.abs(price - terms.price) <= 1e-12 * terms.price) return mid
    if (price < terms.price) high = mid
    else low = mid
  }
  return failures.number
}

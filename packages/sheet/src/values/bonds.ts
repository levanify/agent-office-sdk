import { power } from '@office/core'
import type { Coupons } from './coupons.ts'

export interface Bond { readonly rate: number; readonly redemption: number; readonly coupons: Coupons }
interface Parts { readonly coupon: number; readonly accrued: number; readonly wait: number }
function partsOf({ rate, coupons: { frequency, elapsed, length } }: Bond): Parts {
  const coupon = 100 * rate / frequency
  return { coupon, accrued: coupon * elapsed / length, wait: (length - elapsed) / length }
}
export function priceOf(bond: Bond, yearly: number): number {
  const { redemption, coupons: { count, frequency } } = bond, { coupon, accrued, wait } = partsOf(bond), y = yearly / frequency
  if (count === 1) return (redemption + coupon) / (1 + wait * y) - accrued
  if (y <= -1) return Number.NaN
  let worth = redemption + coupon
  for (let i = 0; i < count - 1; i++) worth = worth / (1 + y) + coupon
  return worth * power(1 + y, -wait) - accrued
}
const tries = 200, exact = 1e-15
export function yieldOf(bond: Bond, price: number): number {
  const { redemption, coupons: { count, frequency, basis, previous, maturity, elapsed, length } } = bond
  if (count === 1) {
    const period = basis === 2 || basis === 3 ? maturity.serial - previous.serial : length
    const coupon = 100 * bond.rate / frequency, accrued = coupon * elapsed / period
    return ((redemption + coupon) / (price + accrued) - 1) * frequency * period / (period - elapsed)
  }
  let low = -frequency, high = 1
  while (priceOf(bond, high) > price && high < 1e9) high *= 2
  let y = bond.rate > 0 && bond.rate < high ? bond.rate : high / 2
  for (let i = 0; i < tries && high - low > exact; i++) {
    const gap = priceOf(bond, y) - price
    if (gap === 0) return y
    if (gap > 0) low = y
    else high = y
    const step = Math.max(1e-7, Math.abs(y) * 1e-7), slope = (priceOf(bond, y + step) - priceOf(bond, y - step)) / (2 * step), next = y - gap / slope
    const better = next > low && next < high ? next : (low + high) / 2
    if (Math.abs(better - y) <= exact * Math.max(1, Math.abs(y))) return better
    y = better
  }
  return y
}
export function durationOf(rate: number, yearly: number, { count, frequency, length, elapsed }: Coupons): number {
  const coupon = 100 * rate / frequency, growth = 1 + yearly / frequency, wait = (length - elapsed) / length
  let worth = 0, weighed = 0
  for (let i = 0; i < count; i++) {
    const time = wait + i, now = (coupon + (i === count - 1 ? 100 : 0)) / power(growth, time)
    worth += now
    weighed += time * now
  }
  return weighed / worth / frequency
}

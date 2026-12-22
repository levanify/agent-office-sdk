import { exponent, logarithm, power } from '@office/core'
import type { ErrorValue } from '../model/cell.ts'
import { lastSerial } from './dates.ts'
import type { Desk } from './desk.ts'
import { toNumber } from './reading.ts'
import { closeEnough, rootNear } from './root-search.ts'
import { firstSerial } from './typed-number.ts'
import { failures, type Block } from './value.ts'
import type { Numbers } from './samples.ts'

export const hasBothSigns = (amounts: Numbers): boolean => amounts.some((n) => n > 0) && amounts.some((n) => n < 0)
const sizeOf = (amounts: Numbers): number => amounts.reduce((sum, n) => sum + Math.abs(n), 0)
function scaled(amounts: Numbers): Numbers {
  const largest = amounts.reduce((maximum, amount) => Math.max(maximum, Math.abs(amount)), 0)
  return amounts.map((amount) => amount / largest)
}
export function worthNow(amounts: Numbers, rate: number): number {
  let growth = 1,
    sum = 0
  for (const amount of amounts) {
    sum += amount / growth
    growth *= 1 + rate
  }
  return sum
}
const otherGuesses: readonly number[] = [0.1, -1 / 11, 2]
export function rateOfReturn(desk: Desk, given: Numbers, guess: number): number | undefined {
  if (!hasBothSigns(given)) return undefined
  const amounts = given.slice(
    given.findIndex((n) => n !== 0),
    given.findLastIndex((n) => n !== 0) + 1,
  )
  if (amounts.length === 2) {
    const [initial = 0, final = 0] = amounts,
      rate = -final / initial - 1
    return Number.isFinite(rate) && rate > -1 ? rate : undefined
  }
  const size = sizeOf(amounts)
  const discounted = (flows: Numbers, rate: number): number => {
    desk.spend(flows.length)
    return worthNow(flows, rate)
  }
  if (Number.isFinite(size)) {
    const gap = (rate: number) => discounted(amounts, rate)
    for (const start of [guess, ...otherGuesses]) {
      const found = rootNear(start, gap(start) < 0 ? 'down' : 'up', gap, size)
      if (found !== undefined && found > closeEnough - 1) return found
    }
  }
  const normalized = scaled(amounts)
  const absolute = normalized.map(Math.abs)
  const magnitude = sizeOf(normalized)
  return steepest(
    guess,
    (rate) => discounted(normalized, rate),
    (rate, residual) =>
      Math.abs(residual) <= exact * magnitude && Math.abs(residual) <= exact * discounted(absolute, rate),
  )
}

export interface DatedFlows {
  readonly amounts: Numbers
  readonly days: Numbers
}
export function datedFlows(
  desk: Desk,
  values: Block,
  dates: Block,
  blanks: 'count as zero' | 'are refused',
): DatedFlows | ErrorValue {
  const read = (block: Block): Numbers | ErrorValue => {
    const found: number[] = []
    for (const value of block.values) {
      if (typeof value === 'boolean' || (value === null && blanks === 'are refused')) return failures.value
      const n = toNumber(value, desk.date1904)
      if (typeof n !== 'number') return n
      found.push(n)
    }
    return found
  }
  const amounts = read(values),
    given = read(dates)
  if ('error' in amounts) return amounts
  if ('error' in given) return given
  const days = given.map(Math.floor),
    [first = 0] = days,
    least = blanks === 'are refused' ? 1 : 0
  return amounts.length !== days.length ||
    days.some((day) => day < first || day < least || day > lastSerial - firstSerial(desk.date1904))
    ? failures.number
    : { amounts, days }
}
export function worthOnFirstDay(
  { amounts, days }: DatedFlows,
  rate: number,
  measure: 'net' | 'absolute' = 'net',
): number {
  const [first = 0] = days
  let sum = 0
  for (const [i, amount] of amounts.entries())
    sum += (measure === 'net' ? amount : Math.abs(amount)) / power(1 + rate, ((days[i] ?? first) - first) / 365)
  return sum
}
const mostHalvings = 100,
  narrow = 1e-8
const mostSteps = 50,
  nudge = 1e-6
function steepest(
  guess: number,
  gap: (rate: number) => number,
  balanced: (rate: number, residual: number) => boolean,
): number | undefined {
  let rate = guess,
    now = gap(rate)
  for (let i = 0; i < mostSteps && Number.isFinite(now); i++) {
    if (balanced(rate, now)) return rate
    const by = (1 + rate) * nudge,
      slope = (gap(rate + by) - gap(rate - by)) / (2 * by),
      next = Math.max(rate - now / slope, (rate - 1) / 2)
    if (!Number.isFinite(next)) return undefined
    rate = next
    now = gap(rate)
  }
  return undefined
}
const step = 0.02,
  farthest = 12,
  exact = 1e-13
function nearestRate(
  guess: number,
  gap: (rate: number) => number,
  balanced: (rate: number, residual: number) => boolean,
): number | undefined {
  const middle = logarithm(1 + guess),
    at = (place: number): number => gap(exponent(place) - 1),
    positive = at(middle) > 0
  for (let away = step; away < farthest + Math.abs(middle); away += step)
    for (const side of [1, -1]) {
      let near = middle + side * (away - step),
        far = middle + side * away
      if (Math.abs(far) > farthest) continue
      const residual = at(far)
      if (!Number.isFinite(residual) || residual > 0 === positive) continue
      for (let i = 0; i < mostHalvings; i++) {
        const half = near + (far - near) / 2
        if (at(half) > 0 === positive) near = half
        else far = half
      }
      const rate = exponent(far) - 1
      if (balanced(rate, gap(rate))) return rate
    }
  return undefined
}
export function datedRateOfReturn(desk: Desk, given: DatedFlows, guess: number): number | undefined {
  const start = Math.max(
    0,
    given.amounts.findIndex((n) => n !== 0),
  )
  let amounts: Numbers = given.amounts.slice(start)
  if (!hasBothSigns(amounts) || guess <= -1) return undefined
  let size = sizeOf(amounts)
  if (!Number.isFinite(size)) {
    amounts = scaled(amounts)
    size = sizeOf(amounts)
  }
  const flows = { amounts, days: given.days.slice(start) }
  const [first = 0] = amounts,
    rest = amounts.reduce((sum, n) => sum + n, 0) - first
  const discounted = (rate: number, measure: 'net' | 'absolute'): number => {
    desk.spend(amounts.length)
    return worthOnFirstDay(flows, rate, measure)
  }
  const gap = (r: number): number => discounted(r, 'net') * Math.sign(first)
  const balanced = (rate: number, residual: number): boolean =>
    Math.abs(residual) <= size * exact && Math.abs(residual) <= discounted(rate, 'absolute') * exact
  if (balanced(guess, gap(guess))) return guess
  let rate = guess === 0 ? 1e-5 : guess
  if (Math.abs(first) > Math.abs(rest) && rate > 0) rate = rate < 1 ? -rate : -0.5
  const below = rate < 0
  let low = below ? -1 : 0,
    high = 0,
    enclosed = below
  for (let i = 0; i <= mostHalvings; i++) {
    const now = gap(rate)
    if (
      enclosed &&
      high - low < (1 + Math.abs(high + low)) * narrow &&
      (below ? Math.abs(now) < size * narrow : gap(low) <= 0 && gap(high) >= 0)
    )
      return rate
    if (now < 0) {
      if (!enclosed) {
        rate *= 2
        continue
      }
      low = rate
    } else {
      high = rate
      enclosed = true
    }
    rate = low + (high - low) / 2
  }
  return steepest(guess, gap, balanced) ?? nearestRate(guess, gap, balanced)
}

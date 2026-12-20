import type { ErrorValue } from '../model/cell.ts'
import type { Desk } from './desk.ts'
import { roundTo } from './rounding.ts'
import { ascending, numbersIn, percentile, type Endpoints } from './samples.ts'
import { Range, Several, failed, failures, type Value } from './value.ts'

export function rankOf(desk: Desk, number: number, among: Value, first: 'largest' | 'smallest', ties: 'first' | 'average' = 'first'): number | ErrorValue {
  if (!(among instanceof Range || among instanceof Several || failed(among))) return failures.value
  const found = numbersIn(desk, [among])
  if ('error' in found) return found
  let ahead = 0, equal = 0
  for (const score of found) {
    if (score === number) equal++
    else if (first === 'largest' ? score > number : score < number) ahead++
  }
  if (equal === 0) return failures.missing
  return ahead + (ties === 'average' ? (equal + 1) / 2 : 1)
}
export function percentileOf(desk: Desk, among: Value, part: number, endpoints: Endpoints = 'inclusive'): number | ErrorValue {
  const found = numbersIn(desk, [among])
  return 'error' in found ? found : percentile(ascending(found), part, endpoints)
}
export function quartileOf(desk: Desk, among: Value, quarter: number, endpoints: Endpoints = 'inclusive'): number | ErrorValue {
  const whole = Math.trunc(quarter)
  return quarter < 0 || whole > 4 ? failures.number : percentileOf(desk, among, whole / 4, endpoints)
}
export function percentRankOf(desk: Desk, among: Value, number: number, digits = 3, variant: Endpoints | 'legacy' = 'inclusive'): number | ErrorValue {
  const found = numbersIn(desk, [among])
  if ('error' in found) return found
  if (digits < 1) return failures.number
  if (found.length === 0) return variant === 'legacy' ? failures.missing : failures.number
  const sorted = ascending(found), above = sorted.findIndex((n) => n >= number), high = sorted[above], low = sorted[above - 1]
  if (high === undefined || high > number && low === undefined) return failures.missing
  if (sorted.length === 1) return variant === 'exclusive' ? 0.5 : 1
  let place = above
  if (high > number && low !== undefined) {
    const span = high - low
    const fraction = Number.isFinite(span) ? (number - low) / span : (number / 2 - low / 2) / (high / 2 - low / 2)
    place = above - 1 + fraction
  }
  const rank = variant === 'exclusive' ? (place + 1) / (sorted.length + 1) : place / (sorted.length - 1)
  return roundTo(rank, digits, Math.floor)
}

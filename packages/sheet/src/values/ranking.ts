import type { ErrorValue } from '../model/cell.ts'
import type { Desk } from './desk.ts'
import { ascending, numbersIn, percentile } from './samples.ts'
import { Range, Several, failed, failures, type Value } from './value.ts'

export function rankOf(desk: Desk, number: number, among: Value, first: 'largest' | 'smallest'): number | ErrorValue {
  if (!(among instanceof Range || among instanceof Several || failed(among))) return failures.value
  const found = numbersIn(desk, [among])
  if ('error' in found) return found
  return found.includes(number) ? 1 + found.filter((n) => first === 'largest' ? n > number : n < number).length : failures.missing
}
export function percentileOf(desk: Desk, among: Value, part: number): number | ErrorValue {
  const found = numbersIn(desk, [among])
  return 'error' in found ? found : percentile(ascending(found), part)
}
export function quartileOf(desk: Desk, among: Value, quarter: number): number | ErrorValue {
  const whole = Math.trunc(quarter)
  return quarter < 0 || whole > 4 ? failures.number : percentileOf(desk, among, whole / 4)
}

import { exponent, logarithm } from '@office/core'
import { betaArea, betaCoordinates, inverseBetaLogOdds, logBetaKernel } from './beta-probability.ts'
import type { Desk } from './desk.ts'
import { sampleSpread } from './sample-spread.ts'
import { numbersIn } from './samples.ts'
import { failures, type Value } from './value.ts'

function degrees(value: number) {
  const count = Math.trunc(value)
  return count > 0 && Number.isSafeInteger(count) ? count : 0
}

export function fDistribution(desk: Desk, ratio: number, numerator: number, denominator: number, cumulative: boolean | 'right' = 'right') {
  const first = degrees(numerator), second = degrees(denominator)
  if (first === 0 || second === 0 || ratio < 0) return failures.number
  if (ratio === 0) {
    if (cumulative === 'right') return 1
    if (cumulative || first > 2) return 0
    return first === 2 ? 1 : failures.number
  }
  const a = first / 2, b = second / 2, logRatio = logarithm(ratio)
  const { x, y, logX, logY } = betaCoordinates(logRatio + logarithm(first / second))
  const base = logBetaKernel(a, b, x, y, logX, logY)
  if (cumulative === false) return exponent(base - logRatio)
  return cumulative === 'right' ? betaArea(desk, b, a, y, x, base) : betaArea(desk, a, b, x, y, base)
}

export function fQuantile(desk: Desk, area: number, numerator: number, denominator: number, upper = true) {
  const first = degrees(numerator), second = degrees(denominator)
  if (first === 0 || second === 0 || area < 0 || area > 1) return failures.number
  if (upper && Math.max(first, second) >= 10_000_000_000) return failures.number
  if (area === 0 || area === 1) return area === (upper ? 1 : 0) ? 0 : failures.number
  const odds = upper ? inverseBetaLogOdds(desk, area, second / 2, first / 2) : inverseBetaLogOdds(desk, area, first / 2, second / 2)
  if (typeof odds !== 'number') return odds
  return exponent(logarithm(second / first) + (upper ? -odds : odds))
}

export function compareVariances(desk: Desk, first: Value, second: Value) {
  const left = numbersIn(desk, [first])
  if ('error' in left) return left
  const right = numbersIn(desk, [second])
  if ('error' in right) return right
  if (left.length < 2 || right.length < 2) return failures.zero
  const one = sampleSpread(left), two = sampleSpread(right)
  if (one.squares === 0 || two.squares === 0) return failures.zero
  const logOdds = 2 * (logarithm(one.scale) - logarithm(two.scale)) + logarithm(one.squares / two.squares)
  const a = (left.length - 1) / 2, b = (right.length - 1) / 2
  const { x, y, logX, logY } = betaCoordinates(logOdds)
  const base = logBetaKernel(a, b, x, y, logX, logY)
  return betaArea(desk, a, b, x, y, base, 'both')
}

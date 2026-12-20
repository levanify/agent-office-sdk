import { exponent, logarithm } from '@office/core'
import { betaArea, betaCoordinates, logBetaKernel } from './beta-probability.ts'
import type { Desk } from './desk.ts'
import { failures } from './value.ts'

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

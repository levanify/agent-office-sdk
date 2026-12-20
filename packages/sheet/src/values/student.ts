import { exponent, logarithm } from '@office/core'
import { betaArea, betaCoordinates, inverseBetaLogOdds, logBetaKernel, logBetaSmallShape } from './beta-probability.ts'
import type { Desk } from './desk.ts'
import { complement } from './probability-complement.ts'
import { failures } from './value.ts'

type Result = 'lower' | 'upper' | 'both' | 'density'

export function student(desk: Desk, t: number, degrees: number, result: Result) {
  const df = Math.trunc(degrees)
  if (df < 1 || !Number.isSafeInteger(df) || (result === 'both' && t < 0)) return failures.number
  return studentAt(desk, t, df, result)
}

export function studentAt(desk: Desk, t: number, df: number, result: Result) {
  if (t === 0 && result !== 'density') return result === 'both' ? 1 : 0.5
  const logDf = logarithm(df), a = df / 2
  const { x, y, logX, logY } = betaCoordinates(logDf - 2 * logarithm(Math.abs(t)))
  if (result === 'density') return exponent((a + 0.5) * logX - logDf / 2 - logBetaSmallShape(0.5, a))
  const both = betaArea(desk, a, 0.5, x, y, logBetaKernel(a, 0.5, x, y, logX, logY))
  if (typeof both !== 'number' || result === 'both') return both
  return (result === 'upper') === (t > 0) ? both / 2 : 1 - both / 2
}

export function studentLegacy(desk: Desk, t: number, degrees: number, tails: number) {
  const count = Math.trunc(tails)
  if (t < 0 || (count !== 1 && count !== 2)) return failures.number
  return student(desk, t, degrees, count === 1 ? 'upper' : 'both')
}

function logCritical(desk: Desk, area: number, df: number) {
  const odds = inverseBetaLogOdds(desk, area, df / 2, 0.5)
  return typeof odds === 'number' ? (logarithm(df) - odds) / 2 : odds
}

export function studentQuantile(desk: Desk, area: number, degrees: number, signed = false) {
  const df = Math.trunc(degrees)
  if (area <= 0 || area > 1 || (signed && area === 1) || df < 1 || !Number.isSafeInteger(df)) return failures.number
  if (area === (signed ? 0.5 : 1)) return 0
  const both = signed ? 2 * (area > 0.5 ? complement(area) : area) : area
  const logValue = logCritical(desk, both, df)
  if (typeof logValue !== 'number') return logValue
  const value = exponent(logValue)
  return signed && area < 0.5 ? -value : value
}

export function studentConfidence(desk: Desk, alpha: number, deviation: number, size: number) {
  const n = Math.trunc(size)
  if (alpha <= 0 || alpha >= 1 || deviation <= 0 || n < 1 || !Number.isSafeInteger(n)) return failures.number
  if (n === 1) return failures.zero
  const logValue = logCritical(desk, alpha, n - 1)
  if (typeof logValue !== 'number') return logValue
  return exponent(logValue + logarithm(deviation) - logarithm(n) / 2)
}

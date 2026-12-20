import { exponent, logarithm } from '@office/core'
import type { Desk } from './desk.ts'
import { logGammaPositive, stirlingCorrection } from './gamma.ts'
import { logOnePlus } from './hyperbolic.ts'
import { failures } from './value.ts'

function logBeta(small: number, large: number) {
  if (large < 12) return logGammaPositive(small) + logGammaPositive(large) - logGammaPositive(large + small)
  return logGammaPositive(small) - small * logarithm(large) + small - (large + small - 0.5) * logOnePlus(small / large)
    + stirlingCorrection(large) - stirlingCorrection(large + small)
}

function logRemainder(offset: number) {
  if (Math.abs(offset) > 0.5) return logOnePlus(offset) - offset
  const t = offset / (2 + offset), square = t * t
  let series = 0
  for (let k = 33; k >= 3; k -= 2) series = 1 / k + square * series
  return t * (2 * square * series - offset)
}

function kernel(a: number, b: number, x: number, y: number, logX: number, logY: number) {
  const small = Math.min(a, b), large = Math.max(a, b)
  if (small < 12) return a * logX + b * logY - logBeta(small, large)
  const center = (logarithm(small) - logOnePlus(small / large)) / 2 - 0.9189385332046728
    + stirlingCorrection(a + b) - stirlingCorrection(a) - stirlingCorrection(b)
  const change = b * x - a * y
  if (Math.abs(change) <= small / 2) return center + a * logRemainder(change / a) + b * logRemainder(-change / b)
  return center + a * (logX + logOnePlus(b / a)) + b * (logY + logOnePlus(a / b))
}

function fraction(desk: Desk, a: number, b: number, x: number) {
  let c = 1, d = 1 / (1 - (a * x + b * x) / (a + 1)), value = d
  const step = (coefficient: number) => {
    c = 1 + coefficient / c
    d = 1 / (1 + coefficient * d)
    const factor = c * d
    value *= factor
    return factor
  }
  for (let m = 1; m <= 100_000; m++) {
    desk.spend(1)
    const twice = a + 2 * m
    step((m / (twice - 1)) * ((b - m) * x / twice))
    const ratio = step(-((a + m) / twice) * (((a + m) * x + b * x) / (twice + 1)))
    if (Math.abs(ratio - 1) <= 2 * Number.EPSILON) return value
  }
  return failures.number
}

function endpoint(shape: number, other: number, width: number, divisor: number) {
  if (shape < 1) return failures.number
  return shape === 1 ? other / width / divisor : 0
}

export function betaDistribution(desk: Desk, observation: number, a: number, b: number, cumulative: boolean, start = 0, end = 1) {
  if (a <= 0 || b <= 0 || start >= end || observation < start || observation > end) return failures.number
  const divisor = Number.isFinite(end - start) ? 1 : 2
  const width = end / divisor - start / divisor
  if (observation === start) return cumulative ? 0 : endpoint(a, b, width, divisor)
  if (observation === end) return cumulative ? 1 : endpoint(b, a, width, divisor)
  const left = observation / divisor - start / divisor, right = end / divisor - observation / divisor
  const x = left / width, y = right / width
  if (cumulative && a === b && x === y) return 0.5
  const logX = x === 0 ? logarithm(left) - logarithm(width) : x > 0.5 ? logOnePlus(-y) : logarithm(x)
  const logY = y === 0 ? logarithm(right) - logarithm(width) : y > 0.5 ? logOnePlus(-x) : logarithm(y)
  const base = kernel(a, b, x, y, logX, logY)
  if (!cumulative) return exponent(base - logX - logY - logarithm(width)) / divisor
  const upper = x * (b + 1) > y * (a + 1)
  const factor = upper ? fraction(desk, b, a, y) : fraction(desk, a, b, x)
  if (typeof factor !== 'number') return factor
  const tail = Math.min(1, exponent(base + logarithm(factor) - logarithm(upper ? b : a)))
  return upper ? 1 - tail : tail
}

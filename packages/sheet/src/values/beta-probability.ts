import { exponent, logarithm } from '@office/core'
import type { Desk } from './desk.ts'
import { logGammaPositive, nearLogDistance, stirlingCorrection } from './gamma.ts'
import { logOnePlus } from './hyperbolic.ts'
import { complement } from './probability-complement.ts'
import { failures } from './value.ts'

export function logBetaSmallShape(small: number, large: number) {
  if (large < 12) return logGammaPositive(small) + logGammaPositive(large) - logGammaPositive(large + small)
  return logGammaPositive(small) - small * logarithm(large) + small - (large + small - 0.5) * logOnePlus(small / large)
    + stirlingCorrection(large) - stirlingCorrection(large + small)
}

export function logBetaKernel(a: number, b: number, x: number, y: number, logX = x > 0.5 ? logOnePlus(-y) : logarithm(x), logY = y > 0.5 ? logOnePlus(-x) : logarithm(y)) {
  const small = Math.min(a, b), large = Math.max(a, b)
  if (small < 12) return a * logX + b * logY - logBetaSmallShape(small, large)
  const center = (logarithm(small) - logOnePlus(small / large)) / 2 - 0.9189385332046728
    + stirlingCorrection(a + b) - stirlingCorrection(a) - stirlingCorrection(b)
  const change = b * x - a * y
  if (Math.abs(change) <= small / 2) return center - a * nearLogDistance(change / a) - b * nearLogDistance(-change / b)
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
  const logX = x === 0 ? logarithm(left) - logarithm(width) : x > 0.5 ? logOnePlus(-y) : logarithm(x)
  const logY = y === 0 ? logarithm(right) - logarithm(width) : y > 0.5 ? logOnePlus(-x) : logarithm(y)
  const base = logBetaKernel(a, b, x, y, logX, logY)
  if (!cumulative) return exponent(base - logX - logY - logarithm(width)) / divisor
  return betaArea(desk, a, b, x, y, base)
}

export function betaArea(desk: Desk, a: number, b: number, x: number, y: number, base = logBetaKernel(a, b, x, y), tails: 'lower' | 'both' = 'lower') {
  if (a === b && x === y) return tails === 'both' ? 1 : 0.5
  const upper = x * (b + 1) > y * (a + 1)
  const factor = upper ? fraction(desk, b, a, y) : fraction(desk, a, b, x)
  if (typeof factor !== 'number') return factor
  const tail = Math.min(1, exponent(base + logarithm(factor) - logarithm(upper ? b : a)))
  if (tails === 'both') return 2 * Math.min(tail, 1 - tail)
  return upper ? 1 - tail : tail
}

export function betaCoordinates(logOdds: number) {
  const common = -logOnePlus(exponent(-Math.abs(logOdds)))
  const logX = common + Math.min(0, logOdds), logY = common - Math.max(0, logOdds)
  return { x: exponent(logX), y: exponent(logY), logX, logY }
}

function onInterval(logOdds: number, start: number, end: number) {
  const { x, y, logX, logY } = betaCoordinates(logOdds)
  const width = end - start
  if (!Number.isFinite(width)) return start * y + end * x
  if (x <= y) return start + (x < 2.2250738585072014e-308 ? exponent(logX + logarithm(width)) : x * width)
  return end - (y < 2.2250738585072014e-308 ? exponent(logY + logarithm(width)) : y * width)
}

export function betaQuantile(desk: Desk, area: number, alpha: number, beta: number, start = 0, end = 1) {
  if (area <= 0 || area > 1 || alpha <= 0 || beta <= 0 || start >= end) return failures.number
  if (area === 1) return end
  const odds = inverseBetaLogOdds(desk, area, alpha, beta)
  return typeof odds === 'number' ? onInterval(odds, start, end) : odds
}

export function inverseBetaLogOdds(desk: Desk, area: number, alpha: number, beta: number) {
  const upper = area > 0.5, target = upper ? complement(area) : area
  const a = upper ? beta : alpha, b = upper ? alpha : beta
  const logOddsLimit = logarithm(Number.MAX_VALUE) - logarithm(Number.MIN_VALUE) + 1
  let low = -logOddsLimit, high = logOddsLimit
  for (let i = 0; i < 72; i++) {
    desk.spend(1)
    const middle = (low + high) / 2
    if (middle === low || middle === high) break
    const { x, y, logX, logY } = betaCoordinates(middle)
    const found = betaArea(desk, a, b, x, y, logBetaKernel(a, b, x, y, logX, logY))
    if (typeof found !== 'number') return found
    if (found === target) return upper ? -middle : middle
    if (found < target) low = middle
    else high = middle
  }
  const point = (low + high) / 2
  return upper ? -point : point
}

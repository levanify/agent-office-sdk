import { exponent, logarithm } from '@office/core'
import type { Desk } from './desk.ts'
import { logGammaPositive, stirlingCorrection } from './gamma.ts'
import { normalBelow, normalDensity } from './normal.ts'
import { failures } from './value.ts'

const iterationLimit = 100_000
const largeShape = 100_000_000
const leastNormal = 2.2250738585072014e-308

function distance(shape: number, x: number, logX: number): number {
  const offset = (x - shape) / shape
  if (Math.abs(offset) > 0.5) return offset - (logX - logarithm(shape))
  const t = offset / (2 + offset), squared = t * t
  let terms = 0
  for (let k = 33; k >= 3; k -= 2) terms = 1 / k + squared * terms
  return t * (offset - 2 * squared * terms)
}

function logKernel(shape: number, x: number, logX: number): number {
  if (shape < 12) return shape * logX - x - logGammaPositive(shape)
  return logarithm(shape) / 2 - 0.9189385332046728 - stirlingCorrection(shape) - shape * distance(shape, x, logX)
}

function largeTail(shape: number, x: number, logX: number, lower: boolean) {
  const offset = (x - shape) / shape
  const eta = Math.sign(offset) * Math.sqrt(2 * distance(shape, x, logX))
  const root = Math.sqrt(shape), z = eta * root
  if (Math.abs(z) > 40) return lower === (x > shape) ? 1 : 0
  const coefficient = Math.abs(offset) < 0.0001 ? -1 / 3 + offset * (1 / 12 - 23 * offset / 540) : 1 / offset - 1 / eta
  const correction = normalDensity(z) * coefficient / root
  return lower ? normalBelow(z) - correction : normalBelow(-z) + correction
}

function probability(desk: Desk, shape: number, x: number, logX: number, lower: boolean) {
  if (shape >= largeShape) return largeTail(shape, x, logX, lower)
  const kernel = logKernel(shape, x, logX)
  if (x < shape + 1) {
    let term = 1, sum = 1
    for (let n = 1; n <= iterationLimit; n++) {
      desk.spend(1)
      term *= x / (shape + n)
      sum += term
      if (term <= sum * Number.EPSILON) {
        const area = Math.min(1, exponent(kernel - logarithm(shape) + logarithm(sum)))
        return lower ? area : 1 - area
      }
    }
  } else {
    let denominator = x - shape + 1, c = Number.POSITIVE_INFINITY, d = 1 / denominator, fraction = d
    for (let n = 1; n <= iterationLimit; n++) {
      desk.spend(1)
      const numerator = n * (shape - n)
      denominator += 2
      c = denominator + numerator / c
      d = 1 / (denominator + numerator * d)
      const ratio = c * d
      fraction *= ratio
      if (Math.abs(ratio - 1) <= 2 * Number.EPSILON) {
        const area = exponent(kernel + logarithm(fraction))
        return lower ? 1 - area : area
      }
    }
  }
  return failures.number
}

export function gammaDistribution(desk: Desk, observation: number, shape: number, scale: number, cumulative: boolean | 'right') {
  if (observation < 0 || shape <= 0 || scale <= 0) return failures.number
  if (observation === 0) {
    if (cumulative === 'right') return 1
    if (cumulative || shape > 1) return 0
    return shape === 1 ? 1 / scale : failures.number
  }
  const x = observation / scale
  if (!Number.isFinite(x)) return cumulative === true ? 1 : 0
  const logX = x < leastNormal ? logarithm(observation) - logarithm(scale) : logarithm(x)
  if (cumulative === false) return exponent(logKernel(shape, x, logX) - logarithm(observation))
  return probability(desk, shape, x, logX, cumulative === true)
}

export function poissonAt(desk: Desk, x: number, mean: number, cumulative: boolean) {
  if (x < 0 || mean < 0) return failures.number
  const count = Math.trunc(x)
  if (count === 0) return exponent(-mean)
  if (mean === 0) return cumulative ? 1 : 0
  const logMean = logarithm(mean)
  return cumulative ? probability(desk, count + 1, mean, logMean, false) : exponent(logKernel(count, mean, logMean) - logarithm(count))
}

export function chiSquareAt(desk: Desk, observation: number, degrees: number, cumulative: boolean | 'right') {
  const whole = Math.trunc(degrees)
  if (whole < 1 || whole > 10_000_000_000) return failures.number
  return gammaDistribution(desk, observation, whole / 2, 2, cumulative)
}

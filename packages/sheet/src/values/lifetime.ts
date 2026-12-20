import { exponent, logarithm } from '@office/core'
import { logOnePlus } from './hyperbolic.ts'
import { failures } from './value.ts'

function accumulated(hazard: number): number {
  const tail = exponent(-hazard)
  if (tail === 1) return hazard
  return tail < 0.5 ? 1 - tail : (tail - 1) * (hazard / logarithm(tail))
}

export function exponentialAt(x: number, rate: number, cumulative: boolean) {
  if (x < 0 || rate <= 0) return failures.number
  if (x === 0) return cumulative ? 0 : rate
  const hazard = rate * x
  return cumulative ? accumulated(hazard) : exponent(logarithm(rate) - hazard)
}

export function weibullAt(x: number, shape: number, scale: number, cumulative: boolean) {
  if (x < 0 || shape <= 0 || scale <= 0) return failures.number
  if (x === 0) {
    if (cumulative || shape > 1) return 0
    return shape === 1 ? 1 / scale : failures.number
  }
  const offset = (x - scale) / scale
  const logRatio = Math.abs(offset) <= 0.5 ? logOnePlus(offset) : logarithm(x) - logarithm(scale)
  const logHazard = shape * logRatio, hazard = exponent(logHazard)
  if (cumulative) return accumulated(hazard)
  if (!Number.isFinite(hazard)) return 0
  return exponent(logarithm(shape) + logHazard - logarithm(x) - hazard)
}

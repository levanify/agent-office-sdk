import { exponent, logarithm } from '@office/core'
import { descendingProduct } from './descending-product.ts'
import type { Desk } from './desk.ts'
import { logOnePlus } from './hyperbolic.ts'
import { logGammaSeries } from './log-gamma.data.ts'
import { unitCircle } from './unit-circle.ts'
import { failures } from './value.ts'

function logGammaNearTwo(offset: number): number {
  return offset * logGammaSeries.reduceRight<number>((sum, term) => term + offset * sum, 0)
}

export function nearLogDistance(offset: number) {
  const t = offset / (2 + offset), squared = t * t
  let terms = 0
  for (let k = 33; k >= 3; k -= 2) terms = 1 / k + squared * terms
  return t * (offset - 2 * squared * terms)
}

export function stirlingCorrection(x: number): number {
  const inverse = 1 / x, square = inverse * inverse
  return inverse * (1 / 12 + square * (-1 / 360 + square * (1 / 1260 + square * (-1 / 1680 + square / 1188))))
}

export function logGammaPositive(x: number): number {
  if (x >= 12) return (x - 0.5) * (logarithm(x) - 1) + 0.4189385332046727 + stirlingCorrection(x)
  if (x < 0.5) return logGammaNearTwo(x) - logOnePlus(x) - logarithm(x)
  if (x < 1.5) return logGammaNearTwo(x - 1) - logOnePlus(x - 1)
  let shift = 0, argument = x
  while (argument > 2.5) {
    argument--
    shift += logarithm(argument)
  }
  return shift + logGammaNearTwo(argument - 2)
}

export function logGamma(x: number) {
  return x <= 0 ? failures.number : logGammaPositive(x)
}

export function gammaAt(desk: Desk, x: number) {
  if (Number.isInteger(x)) return x <= 0 ? failures.number : descendingProduct(desk, x - 1, 1)
  if (x > 0) return exponent(logGammaPositive(x))
  const nearest = Math.round(x)
  const [, sine] = unitCircle(Math.PI * (x - nearest))
  const sign = nearest % 2 === 0 ? Math.sign(sine) : -Math.sign(sine)
  return sign * exponent(logarithm(Math.PI) - logarithm(Math.abs(sine)) - logGammaPositive(1 - x))
}

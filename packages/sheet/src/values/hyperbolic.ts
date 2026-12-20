import { exponent, logarithm } from '@office/core'
import { failures } from './value.ts'

export function scaledHyperbolic(t: number) {
  const decay = exponent(-Math.abs(t))
  const ch = (1 + decay * decay) / 2
  const sh = Math.abs(t) < 0.001 ? t * (1 + t * t * (1 / 6 + t * t / 120)) * decay : Math.sign(t) * (1 - decay * decay) / 2
  return { sh, ch, decay }
}

const reciprocalLimit = 134217728

export function reciprocalHyperbolic(x: number, operation: 'coth' | 'csch' | 'sech') {
  if (Math.abs(x) >= reciprocalLimit) return failures.number
  const { sh, ch, decay } = scaledHyperbolic(x)
  if (operation === 'sech') return decay / ch
  if (sh === 0) return failures.zero
  return (operation === 'coth' ? ch : decay) / sh
}

export function logOnePlus(x: number): number {
  const sum = 1 + x
  return sum === 1 ? x : logarithm(sum) * (x / (sum - 1))
}

const indistinguishableFromTwice = 268435456

export function inverseHyperbolic(x: number, operation: 'asinh' | 'acosh') {
  const size = Math.abs(x)
  if (operation === 'acosh' && x < 1) return failures.number
  if (size >= indistinguishableFromTwice) return Math.sign(x) * (logarithm(size) + logarithm(2))
  if (operation === 'acosh') return logOnePlus(x - 1 + Math.sqrt((x - 1) * (x + 1)))
  const square = x * x
  return Math.sign(x) * logOnePlus(size + square / (1 + Math.sqrt(1 + square)))
}

export function hyperbolicTangent(x: number): number {
  const { sh, ch } = scaledHyperbolic(x)
  return sh / ch
}

export function inverseHyperbolicTangent(x: number) {
  const size = Math.abs(x)
  return size >= 1 ? failures.number : Math.sign(x) * logOnePlus(2 * size / (1 - size)) / 2
}

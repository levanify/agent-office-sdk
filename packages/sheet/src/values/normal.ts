import { failures } from './value.ts'
import { exponent, logarithm } from '@office/core'
import { errorFunction, nearOne, percentagePoints } from './normal.data.ts'

interface Fraction { readonly top: readonly number[]; readonly bottom: readonly number[] }
const sum = (parts: readonly number[], x: number): number => parts.reduceRight((all, part) => all * x + part, 0)
const ratio = ({ top, bottom }: Fraction, x: number): number => sum(top, x) / sum(bottom, x)
const rootOfTwo = 1.4142135623730951, rootOfTwoPi = 2.5066282746310007

export function errorThrough(x: number): number {
  const size = Math.abs(x)
  if (size < 0.84375) return x + x * ratio(errorFunction.small, x * x)
  return Math.sign(x) * (1 - errorBeyond(size))
}
const gaussian = (x: number): number => exponent(-x * x)
function threePointIntegral(start: number, width: number): number {
  const middle = start + width / 2, offset = width * Math.sqrt(3 / 5) / 2
  const weighted = 5 * (gaussian(middle - offset) + gaussian(middle + offset)) + 8 * gaussian(middle)
  return width * (weighted / (9 * Math.sqrt(Math.PI)))
}
export function errorBetween(start: number, end: number): number {
  if (start === end) return 0
  const width = end - start
  if (Math.abs(width) * Math.max(1, Math.abs(start), Math.abs(end)) < 0.005) return threePointIntegral(start, width)
  if (start >= 0.5 && end >= 0.5) return errorBeyond(start) - errorBeyond(end)
  if (start <= -0.5 && end <= -0.5) return errorBeyond(-end) - errorBeyond(-start)
  return errorThrough(end) - errorThrough(start)
}
export function errorBeyond(x: number): number {
  const size = Math.abs(x)
  if (size < 0.84375) { const part = x * ratio(errorFunction.small, x * x); return x < 0.25 ? 1 - (x + part) : 0.5 - (x - 0.5 + part) }
  if (size < 1.25) { const part = ratio(errorFunction.aroundOne, size - 1); return x > 0 ? 1 - nearOne - part : 1 + nearOne + part }
  if (size >= 28) return x > 0 ? 0 : 2
  const within = 1 / (x * x), near = Math.fround(size), part = ratio(size < 1 / 0.35 ? errorFunction.tail : errorFunction.farTail, within)
  const tail = exponent(-near * near - 0.5625) * exponent((near - size) * (near + size) + part) / size
  return x > 0 ? tail : 2 - tail
}
export const normalBelow = (z: number): number => errorBeyond(-z / rootOfTwo) / 2
export const normalDensity = (z: number): number => exponent(-z * z / 2) / rootOfTwoPi
export function normalPoint(below: number): number {
  const q = below - 0.5
  if (Math.abs(q) <= 0.425) return q * ratio(percentagePoints.middle, 0.180625 - q * q)
  const r = Math.sqrt(-logarithm(q < 0 ? below : 1 - below)), size = r <= 5 ? ratio(percentagePoints.outer, r - 1.6) : ratio(percentagePoints.far, r - 5)
  return q < 0 ? -size : size
}

export function standardized(x: number, mean: number, deviation: number) {
  if (deviation <= 0) return failures.number
  const difference = x - mean
  return Number.isFinite(difference) ? difference / deviation : x / deviation - mean / deviation
}
export function normalAt(x: number, mean: number, deviation: number, cumulative: boolean) {
  const z = standardized(x, mean, deviation)
  if (typeof z !== 'number') return z
  return cumulative ? normalBelow(z) : normalDensity(z) / deviation
}
export function normalQuantile(below: number, mean: number, deviation: number) {
  if (below <= 0 || below >= 1 || deviation <= 0) return failures.number
  const z = normalPoint(below), distance = deviation * z
  return Number.isFinite(distance) ? mean + distance : deviation * (z + mean / deviation)
}
export const normalArea = (z: number): number => errorThrough(z / rootOfTwo) / 2

export function lognormalAt(x: number, mean: number, deviation: number, cumulative: boolean) {
  if (x <= 0 || deviation <= 0) return failures.number
  const logX = logarithm(x), z = (logX - mean) / deviation
  return cumulative ? normalBelow(z) : exponent(-z * z / 2 - logX - logarithm(deviation) - logarithm(rootOfTwoPi))
}

export function lognormalQuantile(below: number, mean: number, deviation: number) {
  const quantile = normalQuantile(below, mean, deviation)
  return typeof quantile === 'number' ? exponent(quantile) : quantile
}

export function normalConfidence(alpha: number, deviation: number, size: number) {
  const count = Math.trunc(size)
  if (alpha <= 0 || alpha >= 1 || deviation <= 0 || count < 1) return failures.number
  return -normalPoint(alpha / 2) * (deviation / Math.sqrt(count))
}

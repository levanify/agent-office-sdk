import type { ErrorValue } from '../model/cell.ts'
import type { Numbers } from './samples.ts'
import { failures } from './value.ts'

function sum(numbers: Numbers, term: (value: number) => number) {
  let total = 0, correction = 0
  for (const value of numbers) {
    const add = term(value), next = total + add
    correction += Math.abs(total) >= Math.abs(add) ? (total - next) + add : (add - next) + total
    total = next
  }
  return total + correction
}

export function moment(numbers: Numbers | ErrorValue, measure: 'sample skew' | 'population skew' | 'excess kurtosis') {
  if ('error' in numbers) return numbers
  const n = numbers.length, kurtosis = measure === 'excess kurtosis'
  if (n < (kurtosis ? 4 : 3)) return failures.zero
  let low = Infinity, high = -Infinity
  for (const value of numbers) {
    low = Math.min(low, value)
    high = Math.max(high, value)
  }
  if (low === high) return failures.zero
  const span = high - low, magnitude = Math.max(-low, high)
  const scaled = Number.isFinite(span)
    ? (x: number) => ((x - low) - span / 2) / span
    : (x: number) => x / magnitude
  const mean = sum(numbers, scaled) / n
  const variance = sum(numbers, (x) => {
    const d = scaled(x) - mean
    return d * d
  }) / n
  const central = sum(numbers, (x) => {
    const d = scaled(x) - mean, square = d * d
    return square * (kurtosis ? square : d)
  }) / n
  if (kurtosis) return (n - 1) * ((n + 1) * central / (variance * variance) - 3 * (n - 1)) / ((n - 2) * (n - 3))
  const skew = central / (variance * Math.sqrt(variance))
  return measure === 'population skew' ? skew : skew * Math.sqrt(n * (n - 1)) / (n - 2)
}

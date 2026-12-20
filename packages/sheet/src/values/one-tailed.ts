import { compensatedSum } from './compensated-sum.ts'
import type { Desk } from './desk.ts'
import { normalBelow } from './normal.ts'
import { numbersIn, sampleCenter, type Numbers } from './samples.ts'
import { failures, type Value } from './value.ts'

function* differences(numbers: Numbers, hypothesis: number, divisor: number) {
  for (const value of numbers) {
    yield hypothesis / divisor
    yield -value / divisor
  }
}

export function oneTailedTest(desk: Desk, input: Value, hypothesis: number, sigma: number | undefined) {
  const numbers = numbersIn(desk, [input])
  if ('error' in numbers) return numbers
  const n = numbers.length
  if (n === 0) return failures.missing
  if (sigma !== undefined) {
    if (sigma < 0) return failures.number
    if (sigma === 0) return failures.zero
    let size = Math.abs(hypothesis)
    for (const x of numbers) size = Math.max(size, Math.abs(x))
    let divisor = 1
    const limit = Number.MAX_VALUE / (2 * n)
    while (size / divisor > limit) divisor *= 2
    const distance = compensatedSum(differences(numbers, hypothesis, divisor))
    return normalBelow((distance / sigma) * (divisor / Math.sqrt(n)))
  }
  if (n < 2) return failures.zero
  const { origin, scale, middle } = sampleCenter(numbers)
  const squares = compensatedSum(numbers, (x) => {
    const d = (x - origin) / scale - middle
    return d * d
  })
  if (squares === 0) return failures.zero
  const delta = hypothesis - origin
  const offset = Number.isFinite(delta) ? delta / scale : hypothesis / scale - origin / scale
  return normalBelow((offset - middle) * Math.sqrt(n * (n - 1) / squares))
}

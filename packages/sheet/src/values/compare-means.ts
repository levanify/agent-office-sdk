import type { Desk } from './desk.ts'
import { sampleSpread } from './sample-spread.ts'
import { eachPair, numbersIn } from './samples.ts'
import { studentAt } from './student.ts'
import { type Block, failures } from './value.ts'

function paired(desk: Desk, first: Block, second: Block) {
  const differences: number[] = []
  let divisor = 1
  const problem = eachPair(desk, first, second, (x, y) => {
    if (divisor === 1 && !Number.isFinite(x - y)) {
      divisor = 2
      for (const [i, delta] of differences.entries()) differences[i] = delta / divisor
    }
    differences.push(x / divisor - y / divisor)
  })
  if (problem !== undefined) return problem
  const size = differences.length
  if (size < 2) return failures.zero
  const { origin, scale, middle, squares } = sampleSpread(differences)
  if (squares === 0) return failures.zero
  return { df: size - 1, t: Math.abs(origin / scale + middle) * Math.sqrt(size * (size - 1) / squares) }
}

function independent(desk: Desk, first: Block, second: Block, pooled: boolean) {
  const left = numbersIn(desk, [first])
  if ('error' in left) return left
  const right = numbersIn(desk, [second])
  if ('error' in right) return right
  const m = left.length, n = right.length
  if (m < 2 || n < 2) return failures.zero
  const one = sampleSpread(left), two = sampleSpread(right)
  const scale = Math.max(one.squares === 0 ? 0 : one.scale, two.squares === 0 ? 0 : two.scale)
  if (scale === 0) return failures.zero
  const a = one.squares === 0 ? 0 : one.scale / scale, b = two.squares === 0 ? 0 : two.scale / scale
  const delta = one.origin - two.origin
  const offset = Number.isFinite(delta) ? delta / scale : one.origin / scale - two.origin / scale
  const distance = Math.abs(offset + (a * one.middle - b * two.middle))
  const x = one.squares * a * a, y = two.squares * b * b
  if (pooled) {
    const df = m + n - 2
    return { df, t: distance / Math.sqrt((x + y) / df * (1 / m + 1 / n)) }
  }
  const u = x / (m * (m - 1)), v = y / (n * (n - 1)), variance = u + v
  const df = variance * variance / (u * u / (m - 1) + v * v / (n - 1))
  return { df, t: distance / Math.sqrt(variance) }
}

export function compareMeans(desk: Desk, first: Block, second: Block, tails: number, type: number) {
  const sides = Math.trunc(tails), method = Math.trunc(type)
  if ((sides !== 1 && sides !== 2) || method < 1 || method > 3) return failures.number
  const value = method === 1 ? paired(desk, first, second) : independent(desk, first, second, method === 2)
  if ('error' in value) return value
  return studentAt(desk, value.t, value.df, sides === 1 ? 'upper' : 'both')
}

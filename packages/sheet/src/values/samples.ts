import type { ErrorValue } from '../model/cell.ts'
import { spelledOut } from './block-parts.ts'
import type { Desk } from './desk.ts'
import { toNumber } from './reading.ts'
import { eachNumber, eachValue } from './totals.ts'
import { failures, isFailure, type Block, type Value } from './value.ts'

export type Numbers = readonly number[]
export function numbersIn(desk: Desk, inputs: readonly Value[]): Numbers | ErrorValue {
  const found: number[] = []
  return eachNumber(desk, inputs, (n) => { found.push(n) }) ?? found
}
export function numbersWithWords(desk: Desk, inputs: readonly Value[]): Numbers | ErrorValue {
  const found: number[] = []
  for (const input of inputs) {
    const problem = eachValue(desk, input, (value, inside) => {
      if (inside && value === null) return undefined
      const n = inside && typeof value === 'string' ? 0 : toNumber(value, desk.date1904)
      if (typeof n !== 'number') return n
      found.push(n)
      return undefined
    })
    if (problem !== undefined) return problem
  }
  return found
}
export const ascending = (numbers: Numbers): Numbers => [...numbers].sort((a, b) => a - b)
export const total = (numbers: Numbers): number => { let sum = 0; for (const n of numbers) sum += n; return sum }
export const mean = (numbers: Numbers): number => total(numbers) / numbers.length
export function squaresAround(numbers: Numbers): number {
  const middle = mean(numbers)
  let sum = 0
  for (const n of numbers) sum += (n - middle) * (n - middle)
  return sum
}
export function variance(numbers: Numbers | ErrorValue, of: 'sample' | 'population'): number | ErrorValue {
  if ('error' in numbers) return numbers
  const count = of === 'sample' ? numbers.length - 1 : numbers.length
  return count <= 0 ? failures.zero : squaresAround(numbers) / count
}
export function deviation(numbers: Numbers | ErrorValue, of: 'sample' | 'population'): number | ErrorValue {
  const found = variance(numbers, of)
  return typeof found === 'number' ? Math.sqrt(found) : found
}
export const firstFailure = (...blocks: readonly Block[]): ErrorValue | undefined => { for (const block of blocks) { const { values, rest } = block.filled, found = values.find(isFailure) ?? rest; if (found !== undefined && isFailure(found)) return found } return undefined }
export interface Pairs { readonly xs: Numbers; readonly ys: Numbers }
export function pairsIn(desk: Desk, givenXs: Block, givenYs: Block): Pairs | ErrorValue {
  const problem = firstFailure(givenXs, givenYs), repeated = givenXs.filled.rest !== null && givenYs.filled.rest !== null, xs = repeated ? spelledOut(desk, givenXs) : givenXs, ys = repeated ? spelledOut(desk, givenYs) : givenYs
  if (problem !== undefined) return problem
  if (xs.rows * xs.columns !== ys.rows * ys.columns) return failures.missing
  const left: number[] = [], right: number[] = [], alike = xs.columns === ys.columns
  const rows = alike ? Math.max(xs.filled.rows, ys.filled.rows) : xs.rows, columns = alike ? Math.max(xs.filled.columns, ys.filled.columns) : xs.columns
  for (let r = 0; r < rows; r++) for (let c = 0; c < columns; c++) {
    const x = xs.at(r, c), at = r * xs.columns + c, y = ys.at(Math.floor(at / ys.columns), at % ys.columns)
    if (typeof x === 'number' && typeof y === 'number') { left.push(x); right.push(y) }
  }
  return { xs: left, ys: right }
}
export interface Spread { readonly count: number; readonly meanX: number; readonly meanY: number; readonly xx: number; readonly yy: number; readonly xy: number }
export function spreadOf(desk: Desk, xs: Block, ys: Block): Spread | ErrorValue {
  const pairs = pairsIn(desk, xs, ys)
  if ('error' in pairs) return pairs
  const count = pairs.xs.length, meanX = mean(pairs.xs), meanY = mean(pairs.ys)
  if (count === 0) return failures.zero
  let xy = 0
  for (const [i, x] of pairs.xs.entries()) xy += (x - meanX) * ((pairs.ys[i] ?? 0) - meanY)
  return { count, meanX, meanY, xx: squaresAround(pairs.xs), yy: squaresAround(pairs.ys), xy }
}
export function percentile(sorted: Numbers, part: number): number | ErrorValue {
  if (sorted.length === 0 || !(part >= 0 && part <= 1)) return failures.number
  const at = part * (sorted.length - 1), below = Math.floor(at), low = sorted[below] ?? 0, high = sorted[below + 1] ?? low
  return at === below ? low : low + (high - low) * (at - below)
}
export function onTheLine(desk: Desk, x: number, ys: Block, xs: Block): number | ErrorValue {
  const s = spreadOf(desk, xs, ys)
  return 'error' in s ? s : s.xx === 0 ? failures.zero : s.meanY + s.xy / s.xx * (x - s.meanX)
}

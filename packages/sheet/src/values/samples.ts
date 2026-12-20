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
type Population = 'sample' | 'population'
export function dispersion(numbers: Numbers | ErrorValue, measure: 'absolute' | 'squares' | 'variance' | 'deviation', of: Population = 'population'): number | ErrorValue {
  if ('error' in numbers) return numbers
  const count = of === 'sample' ? numbers.length - 1 : numbers.length
  if (count <= 0) return failures.zero
  let origin = numbers[0] ?? 0, scale = 0
  for (const n of numbers) scale = Math.max(scale, Math.abs(n - origin))
  if (scale === 0) return 0
  if (!Number.isFinite(scale)) {
    origin = 0
    scale = 0
    for (const n of numbers) scale = Math.max(scale, Math.abs(n))
  }
  let sum = 0
  for (const n of numbers) sum += (n - origin) / scale
  const middle = sum / numbers.length
  let spread = 0
  for (const n of numbers) {
    const distance = (n - origin) / scale - middle
    spread += measure === 'absolute' ? Math.abs(distance) : distance * distance
  }
  if (measure === 'absolute') return scale * (spread / numbers.length)
  if (measure === 'deviation') return scale * Math.sqrt(spread / count)
  return scale * (scale * (measure === 'variance' ? spread / count : spread))
}
export const variance = (numbers: Numbers | ErrorValue, of: Population) => dispersion(numbers, 'variance', of)
export const deviation = (numbers: Numbers | ErrorValue, of: Population) => dispersion(numbers, 'deviation', of)
export const firstFailure = (...blocks: readonly Block[]): ErrorValue | undefined => { for (const block of blocks) { const { values, rest } = block.filled, found = values.find(isFailure) ?? rest; if (isFailure(found)) return found } return undefined }
function eachPair(desk: Desk, xs: Block, ys: Block, take: (x: number, y: number) => void): ErrorValue | undefined {
  const problem = firstFailure(xs, ys)
  if (problem !== undefined) return problem
  if (xs.rows * xs.columns !== ys.rows * ys.columns) return failures.missing
  const scan = xs.filled.rest === null ? xs : spelledOut(desk, ys)
  for (let r = 0; r < scan.filled.rows; r++) for (let c = 0; c < scan.filled.columns; c++) {
    const at = r * scan.columns + c
    const x = scan === xs ? scan.at(r, c) : xs.at(Math.floor(at / xs.columns), at % xs.columns)
    const y = scan === xs ? ys.at(Math.floor(at / ys.columns), at % ys.columns) : scan.at(r, c)
    if (typeof x === 'number' && typeof y === 'number') take(x, y)
  }
  return undefined
}
export function pairedSum(desk: Desk, xs: Block, ys: Block, term: (x: number, y: number) => number): number | ErrorValue {
  let total = 0
  return eachPair(desk, xs, ys, (x, y) => { total += term(x, y) }) ?? total
}
export interface Spread { readonly count: number; readonly meanX: number; readonly meanY: number; readonly xx: number; readonly yy: number; readonly xy: number }
export function spreadOf(desk: Desk, xs: Block, ys: Block): Spread | ErrorValue {
  const left: number[] = [], right: number[] = []
  const problem = eachPair(desk, xs, ys, (x, y) => { left.push(x); right.push(y) })
  if (problem !== undefined) return problem
  const count = left.length, meanX = mean(left), meanY = mean(right)
  if (count === 0) return failures.zero
  let xy = 0
  for (const [i, x] of left.entries()) xy += (x - meanX) * ((right[i] ?? 0) - meanY)
  return { count, meanX, meanY, xx: squaresAround(left), yy: squaresAround(right), xy }
}
export type Endpoints = 'inclusive' | 'exclusive'
export function percentile(sorted: Numbers, part: number, endpoints: Endpoints = 'inclusive'): number | ErrorValue {
  if (sorted.length === 0 || !(part >= 0 && part <= 1)) return failures.number
  const at = endpoints === 'exclusive' ? part * (sorted.length + 1) - 1 : part * (sorted.length - 1)
  const below = Math.floor(at), low = sorted[below], high = sorted[below + 1]
  if (low === undefined) return failures.number
  if (at === below) return low
  if (high === undefined) return failures.number
  const fraction = at - below, span = high - low
  return Number.isFinite(span) ? low + span * fraction : low * (1 - fraction) + high * fraction
}
export function onTheLine(desk: Desk, x: number, ys: Block, xs: Block): number | ErrorValue {
  const s = spreadOf(desk, xs, ys)
  return 'error' in s ? s : s.xx === 0 ? failures.zero : s.meanY + s.xy / s.xx * (x - s.meanX)
}

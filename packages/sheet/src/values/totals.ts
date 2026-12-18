import type { ErrorValue, Scalar } from '../model/cell.ts'
import { criterion, type Fits } from './criteria.ts'
import type { Desk } from './desk.ts'
import { toNumber } from './reading.ts'
import { Block, Lambda, LeftOut, Range, Several, failures, isFailure, type Value } from './value.ts'

export function eachValue(desk: Desk, input: Value, take: (value: Scalar, inside: boolean) => ErrorValue | undefined): ErrorValue | undefined {
  if (typeof input !== 'object' || input === null) return take(input, false)
  if (input instanceof LeftOut) return take(0, false)
  if (input instanceof Lambda) return failures.calculation
  if (input instanceof Range || input instanceof Several) {
    let problem: ErrorValue | undefined
    for (const range of input instanceof Range ? [input] : input.ranges) {
      desk.visit(range, (value) => { problem = take(value, true); return problem === undefined })
      if (problem !== undefined) return problem
    }
    return undefined
  }
  if (!(input instanceof Block)) return take(input, false)
  for (const value of input.filled.values) { const problem = take(value, true); if (problem !== undefined) return problem }
  const { rows, columns, rest } = input.filled
  for (let left = rest === null ? 0 : input.rows * input.columns - rows * columns; left > 0; left--) { const problem = take(rest, true); if (problem !== undefined) return problem }
  return undefined
}
export function eachNumber(desk: Desk, inputs: readonly Value[], take: (n: number) => void): ErrorValue | undefined {
  for (const input of inputs) {
    const problem = eachValue(desk, input, (value, inside) => {
      if (typeof value === 'number') { take(value); return undefined }
      if (isFailure(value)) return value
      if (inside) return undefined
      const n = toNumber(value, desk.date1904)
      if (typeof n !== 'number') return n
      take(n)
      return undefined
    })
    if (problem !== undefined) return problem
  }
  return undefined
}
export interface Condition { readonly range: Range; readonly wanted: Scalar }
export function eachWhere(desk: Desk, from: Range, conditions: readonly Condition[], take: (value: Scalar) => ErrorValue | undefined): ErrorValue | undefined {
  const [first, ...others] = conditions.map(({ range, wanted }): { readonly range: Range; readonly fits: Fits } => ({ range, fits: criterion(wanted, desk.date1904) }))
  if (first === undefined) return failures.value
  const { rows, columns } = first.range
  if (others.some((o) => o.range.rows !== rows || o.range.columns !== columns)) return failures.value
  let problem: ErrorValue | undefined
  const judge = (value: Scalar, down: number, right: number): boolean => {
    if (!first.fits(value)) return true
    for (const { range, fits } of others) if (!fits(desk.read(range, down, right))) return true
    problem = take(desk.read(from, down, right))
    return problem === undefined
  }
  if (first.fits(null)) {
    const { rows: tall, columns: wide } = desk.extent(from)
    for (let r = 0; r < Math.min(rows, tall); r++) for (let c = 0; c < Math.min(columns, wide); c++) if (!judge(desk.read(first.range, r, c), r, c)) return problem
  } else desk.visit(first.range, judge)
  return problem
}
export interface Sum { readonly sum: number; readonly count: number }
export function sumWhere(desk: Desk, from: Range, conditions: readonly Condition[]): Sum | ErrorValue {
  let sum = 0, count = 0
  const problem = eachWhere(desk, from, conditions, (value) => {
    if (isFailure(value)) return value
    if (typeof value === 'number') { sum += value; count++ }
    return undefined
  })
  return problem ?? { sum, count }
}
export const sameShape = (from: Range, conditions: readonly Condition[]): boolean => conditions.every(({ range }) => range.rows === from.rows && range.columns === from.columns)
export function countWhere(desk: Desk, conditions: readonly Condition[]): number | ErrorValue {
  const [first, ...others] = conditions.map(({ range, wanted }): { readonly range: Range; readonly fits: Fits } => ({ range, fits: criterion(wanted, desk.date1904) }))
  if (first === undefined) return failures.value
  const { rows, columns } = first.range
  if (others.some((o) => o.range.rows !== rows || o.range.columns !== columns)) return failures.value
  let count = 0
  const rest = (down: number, right: number): boolean => others.every(({ range, fits }) => fits(desk.read(range, down, right)))
  if (!first.fits(null)) { desk.visit(first.range, (value, down, right) => { if (first.fits(value) && rest(down, right)) count++; return undefined }); return count }
  const reaches = conditions.map((c) => desk.extent(c.range)), tall = Math.max(...reaches.map((r) => r.rows)), wide = Math.max(...reaches.map((r) => r.columns))
  if (others.length === 0) { let seen = 0; desk.visit(first.range, (value) => { seen++; if (first.fits(value)) count++; return undefined }); return count + rows * columns - seen }
  for (let r = 0; r < tall; r++) for (let c = 0; c < wide; c++) if (first.fits(desk.read(first.range, r, c)) && rest(r, c)) count++
  return others.every((o) => o.fits(null)) ? count + rows * columns - tall * wide : count
}

import type { ErrorValue, Scalar } from '../model/cell.ts'
import { compare, kindOrder, sameWords, type Plain } from './comparing.ts'
import { hasWildcard, wildcard } from './criteria.ts'
import type { Desk } from './desk.ts'
import { Block, Range, failures, isFailure } from './value.ts'

export interface Line { readonly length: number; readonly whole: number; readonly at: (index: number) => Scalar }
export function lineOf(desk: Desk, from: Range | Block): Line {
  if (from instanceof Block) return { length: from.rows * from.columns, whole: from.rows * from.columns, at: (i) => from.at(Math.floor(i / from.columns), i % from.columns) }
  const { rows, columns } = desk.extent(from), across = from.columns > 1 && from.rows === 1
  return across ? { length: columns, whole: from.columns, at: (i) => desk.read(from, 0, i) } : { length: rows, whole: from.rows, at: (i) => desk.read(from, i, 0) }
}
export const columnOf = (desk: Desk, from: Range | Block, column: number): Line => ({
  length: from instanceof Range ? desk.extent(from).rows : from.rows, whole: from.rows, at: from instanceof Range ? (i) => desk.read(from, i, column) : (i) => from.at(i, column),
})
export const rowOf = (desk: Desk, from: Range | Block, row: number): Line => ({
  length: from instanceof Range ? desk.extent(from).columns : from.columns, whole: from.columns, at: from instanceof Range ? (i) => desk.read(from, row, i) : (i) => from.at(row, i),
})
const order = (value: Scalar, target: Plain): number | undefined => value === null || isFailure(value) || kindOrder(value) !== kindOrder(target) ? undefined : compare(value, target)

export function findSame(line: Line, wanted: Scalar, options: { readonly wildcards?: boolean; readonly backwards?: boolean } = {}): number | ErrorValue {
  if (isFailure(wanted)) return wanted
  const target = wanted ?? 0, like = options.wildcards !== false && typeof target === 'string' && hasWildcard(target) ? wildcard(target) : undefined
  const fits = (v: Scalar): boolean => like !== undefined ? typeof v === 'string' && like.test(v) : typeof target === 'string' ? typeof v === 'string' && sameWords(v, target) : order(v, target) === 0
  if (options.backwards === true) { for (let i = line.length - 1; i >= 0; i--) if (fits(line.at(i))) return i }
  else for (let i = 0; i < line.length; i++) if (fits(line.at(i))) return i
  return failures.missing
}
export function findNearest(line: Line, wanted: Scalar, sorted: 'up' | 'down'): number | ErrorValue {
  if (isFailure(wanted)) return wanted
  const target = wanted ?? 0
  let best = -1
  if (sorted === 'down') {
    for (let i = 0; i < line.length; i++) {
      const gap = order(line.at(i), target)
      if (gap === undefined) continue
      if (gap < 0) break
      best = i
    }
    return best < 0 ? failures.missing : best
  }
  let low = 0, high = line.length - 1
  while (low <= high) {
    const middle = low + high >> 1
    let at = middle, gap = order(line.at(at), target)
    while (at < high && gap === undefined) gap = order(line.at(++at), target)
    if (gap === undefined || gap > 0) { high = middle - 1; continue }
    best = at
    if (gap === 0) { while (best < high && order(line.at(best + 1), target) === 0) best++; return best }
    low = at + 1
  }
  return best < 0 ? failures.missing : best
}

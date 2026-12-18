import type { ErrorValue, Scalar } from '../model/cell.ts'
import type { ColumnIndex } from './column-index.ts'
import { compare, kindOrder, sameWords, type Plain } from './comparing.ts'
import { hasWildcard, wildcard, type Judge } from './criteria.ts'
import type { Desk } from './desk.ts'
import { Block, Range, failures, isFailure } from './value.ts'

interface Indexed { readonly index: ColumnIndex; readonly from: number; readonly to: number }
export interface Line { readonly length: number; readonly whole: number; readonly at: (index: number) => Scalar; readonly indexed?: () => Indexed | undefined }
export const nearby = 64

export function lineOf(desk: Desk, from: Range | Block): Line {
  if (from instanceof Block) return { length: from.rows * from.columns, whole: from.rows * from.columns, at: (i) => from.at(Math.floor(i / from.columns), i % from.columns) }
  return from.columns > 1 && from.rows === 1 ? rowOf(desk, from, 0) : columnOf(desk, from, 0)
}
export function columnOf(desk: Desk, from: Range | Block, column: number): Line {
  if (from instanceof Block) return { length: from.rows, whole: from.rows, at: (i) => from.at(i, column) }
  const { rows } = desk.extent(from), at = from.fromColumn + column
  return {
    length: rows, whole: from.rows, at: (i) => desk.read(from, i, column),
    indexed: () => { const index = desk.indexed(new Range(from.sheet, from.fromRow, at, from.toRow, at)); return index === undefined ? undefined : { index, from: from.fromRow, to: from.fromRow + rows - 1 } },
  }
}
export const rowOf = (desk: Desk, from: Range | Block, row: number): Line => ({
  length: from instanceof Range ? desk.extent(from).columns : from.columns, whole: from.columns, at: from instanceof Range ? (i) => desk.read(from, row, i) : (i) => from.at(row, i),
})
const order = (value: Scalar, target: Plain): number | undefined => value === null || isFailure(value) || kindOrder(value) !== kindOrder(target) ? undefined : compare(value, target)

export function firstFitting(line: Line, judge: Judge, backwards: boolean): number {
  for (let i = 0; i < line.length; i++) {
    const known = i === nearby ? line.indexed?.() : undefined
    if (known !== undefined) { const ends = known.index.ends(known.index.choose(judge), known.from, known.to, backwards ? 'last' : 'first'), row = backwards ? ends.at(-1) : ends[0]; return row === undefined ? -1 : row - known.from }
    const at = backwards ? line.length - 1 - i : i
    if (judge.fits(line.at(at))) return at
  }
  return -1
}
export function sameAs(target: Plain, like: RegExp | undefined, same: (value: Scalar) => boolean): Judge {
  return { fits: like === undefined ? same : (v) => typeof v === 'string' && like.test(v), numbers: typeof target === 'number' ? { around: target } : 'none', texts: like !== undefined ? 'each' : typeof target === 'string' ? { words: target } : 'none', turned: false }
}
export function findSame(line: Line, wanted: Scalar): number | ErrorValue {
  if (isFailure(wanted)) return wanted
  const target = wanted ?? 0, like = typeof target === 'string' && hasWildcard(target) ? wildcard(target) : undefined
  const found = firstFitting(line, sameAs(target, like, typeof target === 'string' ? (v) => typeof v === 'string' && sameWords(v, target) : (v) => order(v, target) === 0), false)
  return found < 0 ? failures.missing : found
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

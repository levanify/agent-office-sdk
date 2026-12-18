import { compareText } from '@office/draw'
import type { ErrorValue, Scalar } from '../model/cell.ts'

export type Plain = Exclude<Scalar, ErrorValue>
const leftoverPlaces = 50, surelyKept = 562949953421312
const place = (x: number): number => ((new Uint32Array(new Float64Array([x]).buffer)[1] ?? 0) >>> 20) & 2047
export function leftover(a: number, b: number, result: number): number {
  const larger = Math.max(Math.abs(a), Math.abs(b))
  return result === 0 || Math.abs(result) * surelyKept > larger || place(larger) - place(result) < leftoverPlaces ? result : 0
}
export const kindOrder = (value: Plain): number => (typeof value === 'number' ? 0 : typeof value === 'string' ? 1 : 2)
const blankLike = (other: Plain): Plain => (typeof other === 'string' ? '' : typeof other === 'boolean' ? false : 0)

export const sameWords = (a: string, b: string): boolean => a === b || a.length === b.length && a.toLowerCase() === b.toLowerCase()

export function compare(left: Plain, right: Plain): number {
  const a = left ?? blankLike(right), b = right ?? blankLike(left)
  if (typeof a === 'number' && typeof b === 'number') return leftover(a, b, a - b)
  if (typeof a === 'string' && typeof b === 'string') return sameWords(a, b) ? 0 : compareText(a, b)
  return typeof a === 'boolean' && typeof b === 'boolean' ? Number(a) - Number(b) : kindOrder(a) - kindOrder(b)
}
export function equal(left: Plain, right: Plain): boolean {
  if (typeof left === 'string' && typeof right === 'string') return sameWords(left, right)
  return compare(left, right) === 0
}

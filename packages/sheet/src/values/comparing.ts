import { compareText, sameText } from '@office/draw'
import type { ErrorValue, Scalar } from '../model/cell.ts'

export type Plain = Exclude<Scalar, ErrorValue>
const leftoverPlaces = 50,
  surelyKept = 562949953421312
const place = (x: number): number => ((new Uint32Array(new Float64Array([x]).buffer)[1] ?? 0) >>> 20) & 2047
export function leftover(a: number, b: number, result: number): number {
  const larger = Math.max(Math.abs(a), Math.abs(b))
  return result === 0 || Math.abs(result) * surelyKept > larger || place(larger) - place(result) < leftoverPlaces
    ? result
    : 0
}
const lastOfFifteen = 1.1e-14
const fifteen = (n: number): number => Number(n.toPrecision(15))
export function apart(a: number, b: number): number {
  const gap = a - b
  return gap === 0 || Math.abs(gap) > Math.max(Math.abs(a), Math.abs(b)) * lastOfFifteen ? gap : fifteen(a) - fifteen(b)
}
export const howNear = (n: number): number => (Math.abs(n) / surelyKept) * 2
export const kindOrder = (value: Plain): number => (typeof value === 'number' ? 0 : typeof value === 'string' ? 1 : 2)
const blankLike = (other: Plain): Plain => (typeof other === 'string' ? '' : typeof other === 'boolean' ? false : 0)

const smallLetter = (code: number): number => (code >= 65 && code <= 90 ? code + 32 : code)
function plainLettersAgree(a: string, b: string): boolean | undefined {
  for (let i = 0; i < a.length; i++) {
    const x = a.charCodeAt(i),
      y = b.charCodeAt(i)
    if (x > 127 || y > 127) return undefined
    if (x !== y && smallLetter(x) !== smallLetter(y)) return false
  }
  return true
}
export const sameWords = (a: string, b: string): boolean =>
  a === b || (a.length === b.length && (plainLettersAgree(a, b) ?? a.toLowerCase() === b.toLowerCase()))

export const wordKey = (text: string): string => text.toLowerCase().toUpperCase()

export function compare(left: Plain, right: Plain): number {
  const a = left ?? blankLike(right),
    b = right ?? blankLike(left)
  if (typeof a === 'number' && typeof b === 'number') return leftover(a, b, a - b)
  if (typeof a === 'string' && typeof b === 'string') return sameWords(a, b) ? 0 : compareText(a, b)
  return typeof a === 'boolean' && typeof b === 'boolean' ? Number(a) - Number(b) : kindOrder(a) - kindOrder(b)
}
export const ties = (left: Plain, right: Plain): boolean =>
  typeof left === 'string' && typeof right === 'string'
    ? left === right ||
      (left.length === right.length &&
        (plainLettersAgree(left, right) ?? (sameWords(left, right) || sameText(left, right))))
    : compare(left, right) === 0
export function equal(left: Plain, right: Plain): boolean {
  if (typeof left === 'string' && typeof right === 'string') return sameWords(left, right)
  return compare(left, right) === 0
}

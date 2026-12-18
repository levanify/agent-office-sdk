import type { ErrorValue, Scalar } from '../model/cell.ts'
import { numberIn } from './typed-number.ts'
import { failures } from './value.ts'

export function toNumber(value: Scalar, date1904 = false): number | ErrorValue {
  if (typeof value === 'number') return value
  if (value === null) return 0
  if (typeof value === 'boolean') return value ? 1 : 0
  return typeof value === 'string' ? numberIn(value, { date1904 }) ?? failures.value : value
}
export function generalText(n: number): string {
  const text = String(Number(n.toPrecision(15)))
  return text.includes('e') ? text.replace(/e([+-])(\d)$/, 'e$10$2').replace('e', 'E') : text
}
export const toText = (value: Exclude<Scalar, ErrorValue>): string =>
  typeof value === 'string' ? value : value === null ? '' : typeof value === 'number' ? generalText(value) : value ? 'TRUE' : 'FALSE'
export function toTruth(value: Scalar): boolean | ErrorValue {
  if (typeof value === 'boolean') return value
  if (value === null) return false
  if (typeof value === 'number') return value !== 0
  if (typeof value !== 'string') return value
  const word = value.toLowerCase()
  return word === 'true' ? true : word === 'false' ? false : failures.value
}

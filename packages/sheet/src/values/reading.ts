import type { ErrorValue, Scalar } from '../model/cell.ts'
import { numberIn } from './typed-number.ts'
import { failures } from './value.ts'

export function toNumber(value: Scalar, date1904 = false, currencyRegion: 'US' | 'GB' = 'US'): number | ErrorValue {
  if (typeof value === 'number') return value
  if (value === null) return 0
  if (typeof value === 'boolean') return value ? 1 : 0
  return typeof value === 'string' ? (numberIn(value, { date1904, currencyRegion }) ?? failures.value) : value
}
export function generalText(n: number): string {
  const rounded = Number(n.toPrecision(15)),
    text = String(rounded),
    room = 20
  if (text.length <= room && !text.includes('e')) return text
  const exponent = rounded.toExponential()
  const [digits = '', power] = exponent.split('e'),
    shift = Number(power)
  if (shift < 0 && shift >= -room) {
    const expanded = `${rounded < 0 ? '-' : ''}0.${'0'.repeat(-shift - 1)}${digits.replace(/[.-]/g, '')}`
    if (expanded.length <= room) return expanded
  }
  return exponent.replace(/e([+-])(\d)$/, 'e$10$2').replace('e', 'E')
}
export const toText = (value: Exclude<Scalar, ErrorValue>): string =>
  typeof value === 'string'
    ? value
    : value === null
      ? ''
      : typeof value === 'number'
        ? generalText(value)
        : value
          ? 'TRUE'
          : 'FALSE'
export function toTruth(value: Scalar): boolean | ErrorValue {
  if (typeof value === 'boolean') return value
  if (value === null) return false
  if (typeof value === 'number') return value !== 0
  if (typeof value !== 'string') return value
  const word = value.toLowerCase()
  return word === 'true' ? true : word === 'false' ? false : failures.value
}

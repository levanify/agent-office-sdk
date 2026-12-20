import { failures } from './value.ts'

type SignedBase = 2 | 8 | 16
type Conversion = readonly [number, 10, SignedBase, number | undefined]
  | readonly [string, SignedBase, SignedBase, number | undefined]
  | readonly [string, SignedBase, 10]
const tenDigits = { 2: 1_024, 8: 1_073_741_824, 16: 1_099_511_627_776 } as const
const alphabet = '0123456789ABCDEFGHIJKLMNOPQRSTUVWXYZ'

export function decimalDigits(text: string, radix: number): number | typeof failures.number {
  const base = Math.trunc(radix)
  if (base < 2 || base > 36 || text.length > 255 || !/^[A-Za-z0-9]+$/.test(text)) return failures.number
  let value = 0n
  const factor = BigInt(base)
  for (const letter of text.toUpperCase()) {
    const digit = alphabet.indexOf(letter)
    if (digit < 0 || digit >= base) return failures.number
    value = value * factor + BigInt(digit)
  }
  const number = Number(value)
  return Number.isFinite(number) ? number : failures.number
}

export function baseDigits(number: number, radix: number, width = 0) {
  const value = Math.trunc(number), base = Math.trunc(radix), size = Math.trunc(width)
  if (value < 0 || !Number.isSafeInteger(value) || base < 2 || base > 36 || size < 0 || size > 255) return failures.number
  return value.toString(base).toUpperCase().padStart(size, '0')
}

function signedInput(digits: string, radix: SignedBase) {
  if (digits.length > 10) return failures.number
  const value = decimalDigits(digits, radix)
  if (typeof value !== 'number') return failures.number
  const modulus = tenDigits[radix]
  return value >= modulus / 2 ? value - modulus : value
}

export function convertSigned(...[input, from, to, places]: Conversion) {
  const value = from === 10 ? Math.trunc(input) : signedInput(input, from)
  if (typeof value !== 'number' || to === 10) return value
  const modulus = tenDigits[to], width = places === undefined ? undefined : Math.trunc(places)
  if (value < -modulus / 2 || value >= modulus / 2 || (width !== undefined && (width < 1 || width > 10))) return failures.number
  if (value < 0) return baseDigits(value + modulus, to, 10)
  const digits = baseDigits(value, to, width)
  return typeof digits === 'string' && width !== undefined && digits.length > width ? failures.number : digits
}

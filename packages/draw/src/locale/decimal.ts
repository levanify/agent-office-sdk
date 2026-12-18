export interface Decimal { readonly digits: string; readonly point: number }

export function decimalOf(value: number): Decimal {
  const size = Math.abs(value), [mantissa = '0', power = '0'] = size.toExponential(14).split('e')
  const digits = mantissa.replace('.', '').replace(/(?<!0)0+$/, '')
  return digits === '' ? { digits: '', point: 0 } : { digits, point: Number(power) + 1 }
}
export const shifted = (x: Decimal, by: number): Decimal => (x.digits === '' ? x : { digits: x.digits, point: x.point + by })
export function rounded(x: Decimal, places: number): Decimal {
  const kept = x.point + places
  if (kept >= x.digits.length) return x
  if (kept < 0) return { digits: '', point: 0 }
  const up = (x.digits[kept] ?? '0') >= '5'
  const head = x.digits.slice(0, kept)
  if (!up) return trimmed(head, x.point)
  const nines = /(?<!9)9+$/.exec(head)?.[0].length ?? 0
  const before = head.slice(0, head.length - nines)
  if (before === '') return { digits: '1', point: x.point + 1 }
  return { digits: before.slice(0, -1) + String(Number(before.slice(-1)) + 1), point: x.point }
}
function trimmed(digits: string, point: number): Decimal {
  const rest = digits.replace(/(?<!0)0+$/, '')
  return rest === '' ? { digits: '', point: 0 } : { digits: rest, point }
}
export const wholeDigits = (x: Decimal): string => (x.point <= 0 ? '' : x.digits.slice(0, x.point).padEnd(x.point, '0'))
export const decimalDigits = (x: Decimal): string => (x.point >= 0 ? x.digits.slice(x.point) : '0'.repeat(-x.point) + x.digits)
export const numberOf = (x: Decimal): number => Number(`0.${x.digits === '' ? '0' : x.digits}e${x.point}`)

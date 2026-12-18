import { decimalDigits, decimalOf, rounded, shifted, wholeDigits, type Decimal } from './decimal.ts'

export const generalWidth = 11
const plain = (x: Decimal, point: string): string => `${x.point > 0 ? wholeDigits(x) : '0'}${decimalDigits(x) === '' ? '' : point + decimalDigits(x)}`

export function scientific(x: Decimal, places: number, point: string): string {
  const one = rounded(shifted(x, 1 - x.point), places)
  const power = x.point - 1 + (one.point > 1 ? 1 : 0)
  return `${one.digits === '' ? '0' : one.digits.slice(0, 1)}${one.digits.length > 1 ? point + one.digits.slice(1) : ''}E${power < 0 ? '-' : '+'}${String(Math.abs(power)).padStart(2, '0')}`
}
export function generalText(value: number, width: number = generalWidth, point = '.'): string | undefined {
  const x = decimalOf(value), sign = value < 0 && x.digits !== '' ? '-' : ''
  if (x.digits === '') return '0'
  const room = Math.min(width - (width < generalWidth ? sign.length : 0), generalWidth)
  const whole = plain(x, point)
  if (whole.length <= room) return sign + whole
  if (x.point > -4 && Math.max(1, x.point) <= room) {
    const short = rounded(x, Math.max(0, room - Math.max(1, x.point) - 1))
    if (short.digits !== '') {
      const text = plain(short, point)
      if (text.length <= room) return sign + text
    }
  }
  const tail = Math.abs(x.point - 1) >= 100 ? 5 : 4
  const places = Math.min(5, room - tail - 2)
  const text = scientific(x, Math.max(0, places), point)
  return text.length <= room || room === generalWidth ? sign + text : undefined
}

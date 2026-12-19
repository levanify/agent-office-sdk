import { decimalDigits, decimalOf, rounded, shifted, wholeDigits, type Decimal } from './decimal.ts'
import type { DigitMark, Piece, Section } from './format-code.ts'
import { ShownText } from './shown-text.ts'

export interface Signs { readonly point: string; readonly thousands: string }

export function numberText(out: ShownText, value: number, section: Section, signs: Signs, negative: boolean): void {
  const point = section.pieces.findIndex((p) => p.kind === 'point'), places = point < 0 ? 0 : marksIn(section.pieces.slice(point)).length
  const number = rounded(shifted(decimalOf(value), section.shift), places)
  if (negative && number.digits !== '') out.text('-')
  putNumber(out, number, section.pieces, section.grouped, signs)
}
const marksIn = (pieces: readonly Piece[]): readonly DigitMark[] => pieces.flatMap((p) => (p.kind === 'digit' ? [p.mark] : []))

function putNumber(out: ShownText, x: Decimal, pieces: readonly Piece[], grouped: boolean, signs: Signs): void {
  const point = pieces.findIndex((p) => p.kind === 'point'), front = point < 0 ? pieces : pieces.slice(0, point)
  putWhole(out, wholeDigits(x), front, grouped ? signs.thousands : '', point >= 0 && marksIn(front).length === 0)
  if (point < 0) return
  out.text(signs.point)
  putDecimals(out, decimalDigits(x), pieces.slice(point + 1))
}
export function putWhole(out: ShownText, digits: string, pieces: readonly Piece[], separator: string, always = false): void {
  const marks = marksIn(pieces)
  let left = marks.length, first = true
  if (always) out.text(digits)
  for (const p of pieces) {
    if (p.kind !== 'digit') { out.piece(p); continue }
    const at = digits.length - left
    if (first && at > 0) for (let i = 0; i < at; i++) { out.text(digits.charAt(i)); separate(out, digits.length - i - 1, separator) }
    first = false
    const digit = at >= 0 ? digits.charAt(at) : p.mark === '0' ? '0' : ''
    left--
    if (digit !== '') { out.text(digit); separate(out, left, separator) }
    else if (p.mark === '?') { out.blank('0'); if (separator !== '' && left > 0 && left % 3 === 0) out.blank(separator) }
  }
}
function separate(out: ShownText, left: number, separator: string): void {
  if (separator !== '' && left > 0 && left % 3 === 0) out.text(separator)
}
export function putDecimals(out: ShownText, digits: string, pieces: readonly Piece[]): void {
  let at = 0
  for (const p of pieces) {
    if (p.kind !== 'digit') { out.piece(p); continue }
    const digit = digits.charAt(at++)
    if (digit !== '') out.text(digit)
    else if (p.mark === '0') out.text('0')
    else if (p.mark === '?') out.blank('0')
  }
}

export function scientificText(out: ShownText, value: number, section: Section, signs: Signs): void {
  const at = section.pieces.findIndex((p) => p.kind === 'power'), front = section.pieces.slice(0, at), back = section.pieces.slice(at + 1), mark = section.pieces[at]
  const point = front.findIndex((p) => p.kind === 'point'), wholeMarks = marksIn(point < 0 ? front : front.slice(0, point)).length, places = point < 0 ? 0 : marksIn(front.slice(point)).length
  const x = decimalOf(value), step = Math.max(1, wholeMarks)
  let power = x.digits === '' ? 0 : floorTo(x.point - 1, step), shown = rounded(shifted(x, -power), places)
  if (shown.point > step) { power += step; shown = rounded(shifted(x, -power), places) }
  putNumber(out, shown, x.digits === '' ? front.map((p, i) => (p.kind === 'digit' && (point < 0 || i < point) ? { kind: 'digit', mark: '0' } : p)) : front, section.grouped, signs)
  if (mark?.kind !== 'power') return
  out.text(mark.letter)
  const first = back.findIndex((p) => p.kind === 'digit')
  for (const p of back.slice(0, Math.max(0, first))) out.piece(p)
  out.text(power < 0 ? '-' : mark.plus ? '+' : '')
  putWhole(out, power === 0 ? '' : String(Math.abs(power)), zeroAtEnd(back.slice(Math.max(0, first))), '')
}
const floorTo = (x: number, step: number): number => Math.floor(x / step) * step
function zeroAtEnd(pieces: readonly Piece[]): readonly Piece[] {
  const last = pieces.findLastIndex((p) => p.kind === 'digit')
  return pieces.map((p, i) => (i === last ? { kind: 'digit', mark: '0' } : p))
}

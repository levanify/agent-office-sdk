import { decimalOf, numberOf, shifted } from './decimal.ts'
import type { DigitMark, Piece, Section } from './format-code.ts'
import { putWhole } from './number-text.ts'
import type { ShownText } from './shown-text.ts'

function fractionOf(value: number, section: Section) {
  const over = section.pieces.findIndex((p) => p.kind === 'over' || p.kind === 'over_fixed'),
    slash = section.pieces[over]
  const front = section.pieces.slice(0, over),
    back = section.pieces.slice(over + 1)
  const topFrom = startOfTop(front),
    whole = front.slice(0, topFrom),
    top = front.slice(topFrom),
    mixed = whole.some((p) => p.kind === 'digit')
  const most = count(back) === 0 ? 1 : Number('9'.repeat(Math.min(5, count(back))))
  const exact = section.shift === 0 ? Math.abs(value) : numberOf(shifted(decimalOf(value), section.shift)),
    units = mixed ? Math.floor(exact) : 0,
    rest = exact - units
  const [a, b] = slash?.kind === 'over_fixed' ? [Math.round(rest * slash.by), slash.by] : nearest(rest, most)
  return { exact, units, a, b, mixed, whole, top, slash, back }
}
export function fractionRounds(value: number, section: Section): boolean {
  const { exact, units, a, b } = fractionOf(value, section)
  return units + a / b !== exact
}
export function fractionText(out: ShownText, value: number, section: Section): void {
  const { units, a, b, mixed, whole, top, slash, back } = fractionOf(value, section)
  const carried = mixed && a === b ? 1 : 0,
    above = carried === 1 ? 0 : a,
    shownUnits = units + carried
  const marks = marksIn(whole),
    topZero = marksIn(top).includes('0'),
    lastMark = whole.findLastIndex((p) => p.kind === 'digit')
  if (mixed) {
    const units0 = shownUnits === 0 && (above !== 0 || (topZero && marks.at(-1) === '#')),
      between = whole.slice(lastMark + 1)
    putWhole(out, units0 ? '' : String(shownUnits), whole.slice(0, lastMark + 1), '')
    if (above === 0 && !topZero) {
      blanks(out, marks.includes('?'), between, top, slash, back)
      return
    }
    const hidden = units0 && !marks.includes('0'),
      kept = marks.includes('?') || marksIn(top).includes('?')
    for (const p of between)
      if (!hidden || p.kind === 'skip') out.piece(p)
      else if (kept) out.blank('0')
  } else for (const p of whole) out.piece(p)
  putWhole(out, String(above), top, '')
  if (slash?.kind === 'over_fixed') {
    out.text(`/${slash.text}`)
    for (const p of back) out.piece(p)
    return
  }
  out.text('/')
  putBelow(out, String(b), back)
}
const marksIn = (pieces: readonly Piece[]): readonly DigitMark[] =>
  pieces.flatMap((p) => (p.kind === 'digit' ? [p.mark] : []))
const count = (pieces: readonly Piece[]): number => marksIn(pieces).length

function startOfTop(front: readonly Piece[]): number {
  let i = front.findLastIndex((p) => p.kind === 'digit')
  while (i > 0 && front[i - 1]?.kind === 'digit') i--
  return Math.max(0, i)
}
function blanks(
  out: ShownText,
  always: boolean,
  between: readonly Piece[],
  top: readonly Piece[],
  slash: Piece | undefined,
  back: readonly Piece[],
): void {
  const last = back.findLastIndex((p) => p.kind === 'digit'),
    inside = [...between, ...top, ...back.slice(0, last + 1)]
  if (always || slash?.kind === 'over_fixed' || marksIn(inside).includes('?')) {
    for (const p of inside) out.blank(p.kind === 'skip' ? p.like : '0')
    out.blank('/')
    if (slash?.kind === 'over_fixed') for (const digit of slash.text) out.blank(digit)
  }
  for (const p of back.slice(last + 1)) out.piece(p)
}
function putBelow(out: ShownText, digits: string, pieces: readonly Piece[]): void {
  const marks = marksIn(pieces),
    zeros = marks.length - Math.max(0, marks.indexOf('0')),
    padded = marks.includes('0') ? digits.padStart(zeros, '0') : digits
  let at = 0
  for (const p of pieces) {
    if (p.kind !== 'digit') {
      out.piece(p)
      continue
    }
    const digit = padded.charAt(at++)
    if (digit !== '') out.text(digit)
    else if (p.mark !== '#') out.blank('0')
  }
}
export function nearest(value: number, most: number): readonly [number, number] {
  let top = Math.floor(value),
    below = 1,
    lastTop = 1,
    lastBelow = 0,
    rest = value - top
  while (rest > 1e-10) {
    const next = Math.floor(1 / rest),
      nextBelow = next * below + lastBelow
    if (nextBelow > most) break
    const nextTop = next * top + lastTop
    lastTop = top
    lastBelow = below
    top = nextTop
    below = nextBelow
    rest = 1 / rest - next
  }
  return [top, below]
}

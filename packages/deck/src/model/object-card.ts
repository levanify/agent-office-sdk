import type { ObjectFile } from './embedded-object.ts'
import { letterWidths } from './letter-widths.data.ts'

export const cardSize = { width: 132, height: 84 } as const
const perPoint = 10,
  room = 118,
  looks = {
    spreadsheet: { says: 'Excel', dark: 0x1d6f42, light: 0xa9d5bb },
    document: { says: 'Word', dark: 0x2b579a, light: 0xb0c6e8 },
    deck: { says: 'PowerPoint', dark: 0xb7472a, light: 0xf0bfb1 },
  } as const,
  records = {
    header: 1,
    polygon: 86,
    windowSize: 9,
    windowStart: 10,
    viewSize: 11,
    viewStart: 12,
    end: 14,
    mapMode: 17,
    backMode: 18,
    textAlign: 22,
    textColour: 24,
    select: 37,
    pen: 38,
    brush: 39,
    drop: 40,
    font: 82,
    text: 84,
  } as const

function widthOf(letter: string): number {
  if (/^\p{M}|\u200d$/u.test(letter)) return 0
  const plain = letter.normalize('NFD').charAt(0)
  return letterWidths.get(plain) ?? ((letter.codePointAt(0) ?? 0) < 0x1100 ? 0.62 : 1)
}
const wide = (text: string, size: number): number => Array.from(text).reduce((sum, c) => sum + widthOf(c), 0) * size
function shortened(name: string, size: number): string {
  const said = name.replace(/\p{Cc}+/gu, ' ').trim()
  if (wide(said, size) <= room) return said
  const parts = said.match(/\P{M}\p{M}*/gu) ?? []
  while (parts.length > 0 && wide(`${parts.join('')}…`, size) > room) parts.pop()
  return `${parts.join('').trimEnd()}…`
}
function longs(...numbers: readonly number[]): Uint8Array {
  const bytes = new Uint8Array(numbers.length * 4),
    view = new DataView(bytes.buffer)
  for (const [i, n] of numbers.entries()) view.setInt32(i * 4, n, true)
  return bytes
}
function shorts(...numbers: readonly number[]): Uint8Array {
  const bytes = new Uint8Array(numbers.length * 2),
    view = new DataView(bytes.buffer)
  for (const [i, n] of numbers.entries()) view.setUint16(i * 2, n, true)
  return bytes
}
function joined(parts: readonly Uint8Array[]): Uint8Array {
  const all = new Uint8Array(Math.ceil(parts.reduce((sum, p) => sum + p.length, 0) / 4) * 4)
  let at = 0
  for (const part of parts) {
    all.set(part, at)
    at += part.length
  }
  return all
}
function record(kind: number, ...parts: readonly Uint8Array[]): Uint8Array {
  const data = joined(parts)
  return joined([longs(kind, data.length + 8), data])
}
const units = (n: number): number => Math.round(n * perPoint)
const inGdi = (colour: number): number => ((colour & 0xff) << 16) | (colour & 0xff00) | (colour >> 16)
function shape(fill: number, line: number, ...points: readonly (readonly [number, number])[]): readonly Uint8Array[] {
  const xs = points.map(([x]) => units(x)),
    ys = points.map(([, y]) => units(y))
  return [
    record(records.brush, longs(1, 0, inGdi(fill), 0)),
    record(records.pen, longs(2, 0, 5, 0, inGdi(line))),
    record(records.select, longs(1)),
    record(records.select, longs(2)),
    record(
      records.polygon,
      longs(Math.min(...xs), Math.min(...ys), Math.max(...xs), Math.max(...ys), points.length),
      shorts(...points.flatMap(([x, y]) => [units(x), units(y)])),
    ),
    record(records.select, longs(0x80000005)),
    record(records.select, longs(0x80000007)),
    record(records.drop, longs(1)),
    record(records.drop, longs(2)),
  ]
}
function line(text: string, top: number, size: number, colour: number): readonly Uint8Array[] {
  const codes = Array.from({ length: text.length }, (_, i) => text.charCodeAt(i)),
    steps = Array.from(text).flatMap((c) => [units(widthOf(c) * size), ...(c.length > 1 ? [0] : [])]),
    across = steps.reduce((sum, n) => sum + n, 0),
    left = Math.round((units(cardSize.width) - across) / 2),
    letters = joined([shorts(...codes)]),
    box = [left, units(top), left + across, units(top + size * 1.2)] as const
  const family = shorts(...Array.from('Arial'.padEnd(32, '\0'), (c) => c.charCodeAt(0)))
  return [
    record(
      records.font,
      longs(1, -units(size), 0, 0, 0, 400),
      new Uint8Array([0, 0, 0, 1, 0, 0, 0, 0]),
      family,
      new Uint8Array(228),
    ),
    record(records.select, longs(1)),
    record(records.textColour, longs(inGdi(colour))),
    record(
      records.text,
      longs(...box, 2, 0, 0, left, units(top), codes.length, 76, 0, ...box, 76 + letters.length),
      letters,
      longs(...steps),
    ),
    record(records.select, longs(0x8000000d)),
    record(records.drop, longs(1)),
  ]
}
export function objectCard(name: string, kind: ObjectFile['kind']): Uint8Array {
  const { says, dark, light } = looks[kind],
    { width, height } = cardSize,
    across = units(width),
    down = units(height),
    left = width / 2 - 14
  const drawn = [
    record(records.mapMode, longs(8)),
    record(records.windowStart, longs(0, 0)),
    record(records.windowSize, longs(across, down)),
    record(records.viewStart, longs(0, 0)),
    record(records.viewSize, longs(across, down)),
    record(records.backMode, longs(1)),
    record(records.textAlign, longs(0)),
    ...shape(0xffffff, 0xbfbfbf, [0.5, 0.5], [width - 0.5, 0.5], [width - 0.5, height - 0.5], [0.5, height - 0.5]),
    ...shape(dark, dark, [left, 8], [left + 19, 8], [left + 28, 17], [left + 28, 44], [left, 44]),
    ...shape(light, dark, [left + 19, 8], [left + 28, 17], [left + 19, 17]),
    ...line(shortened(name, 10), 50, 10, 0x262626),
    ...line(says, 65, 9, 0x595959),
    record(records.end, longs(0, 0, 20)),
  ]
  const size = 108 + drawn.reduce((sum, r) => sum + r.length, 0),
    hundredths = (points: number) => Math.round((points * 2540) / 72)
  const head = record(
    records.header,
    longs(0, 0, across - 1, down - 1, 0, 0, hundredths(width), hundredths(height)),
    longs(0x464d4520, 0x10000, size, drawn.length + 1),
    shorts(3, 0),
    longs(0, 0, 0, 7200, 7200, 254, 254, 0, 0, 0, 254_000, 254_000),
  )
  return joined([head, ...drawn])
}

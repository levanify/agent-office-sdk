import { Alignment, Borders, Colour, Fill, Font, type Line } from '../model/style.ts'
import { joinXls, long, words } from './xls-binary.ts'
import type { Biff } from './xls-records.ts'
import { binaryRecord, binaryString } from './xlsb-output.ts'
import { binaryText, invalidBinary } from './xlsb-records.ts'

const underline = ['none', 'single', 'double'] as const
const raised = ['none', 'superscript', 'subscript'] as const
const fills: readonly Fill['pattern'][] = [
  'none',
  'solid',
  'mediumGray',
  'darkGray',
  'lightGray',
  'darkHorizontal',
  'darkVertical',
  'darkDown',
  'darkUp',
  'darkGrid',
  'darkTrellis',
  'lightHorizontal',
  'lightVertical',
  'lightDown',
  'lightUp',
  'lightGrid',
  'lightTrellis',
  'gray125',
  'gray0625',
]
const lines: readonly Line['kind'][] = [
  'none',
  'thin',
  'medium',
  'dashed',
  'dotted',
  'thick',
  'double',
  'hair',
  'mediumDashed',
  'dashDot',
  'mediumDashDot',
  'dashDotDot',
  'mediumDashDotDot',
  'slantDashDot',
]
const across: readonly Alignment['across'][] = [
  'general',
  'left',
  'center',
  'right',
  'fill',
  'justify',
  'centerContinuous',
  'distributed',
]
const down: readonly Alignment['down'][] = ['top', 'center', 'bottom', 'justify', 'distributed']

function colour(body: Biff, at: number): Colour {
  const kind = body.byte(at) >>> 1,
    index = body.byte(at + 1)
  if (kind === 3) {
    const raw = body.word(at + 2),
      tint = (raw > 32767 ? raw - 65536 : raw) / 32767
    return Colour.parse({ theme: index, ...(raw === 0 ? {} : { tint: Math.max(-1, tint) }) })
  }
  if (kind === 2) {
    const hex = (i: number) =>
      body
        .byte(at + i)
        .toString(16)
        .padStart(2, '0')
    return Colour.parse({ rgb: ('#' + hex(4) + hex(5) + hex(6)).toUpperCase() })
  }
  if (kind === 1) return Colour.parse({ indexed: index })
  return { auto: true }
}
function colorBytes(c: Colour | undefined) {
  if (c === undefined || 'auto' in c) return Uint8Array.of(1, 0, 0, 0, 0, 0, 0, 255)
  if ('theme' in c) {
    const tint = Math.round((c.tint ?? 0) * 32767)
    return Uint8Array.of(7, c.theme, tint, tint >> 8, 0, 0, 0, 255)
  }
  if ('indexed' in c) return Uint8Array.of(3, c.indexed, 0, 0, 0, 0, 0, 255)
  const rgb = Number.parseInt(c.rgb.slice(1), 16)
  return Uint8Array.of(5, 0, 0, 0, rgb >>> 16, rgb >>> 8, rgb, 255)
}
export function binaryFont(body: Biff) {
  const size = body.word(0) / 20,
    flags = body.word(2),
    line = body.byte(8)
  const name = binaryText(body, 21)
  if (size <= 0 || size > 409 || name.length > 31 || body.bytes.length !== 25 + name.length * 2)
    invalidBinary('Invalid font.')
  const scheme = body.byte(20)
  return Font.parse({
    name,
    size,
    bold: body.word(4) >= 700,
    italic: (flags & 2) !== 0,
    strike: (flags & 8) !== 0,
    underline: line === 33 ? 'singleAccounting' : line === 34 ? 'doubleAccounting' : (underline[line] ?? 'none'),
    raised: raised[body.word(6)] ?? 'none',
    colour: colour(body, 12),
    ...(scheme === 1 ? { scheme: 'major' } : scheme === 2 ? { scheme: 'minor' } : {}),
  })
}
export function fontBytes(font: Font) {
  const line =
    font.underline === 'singleAccounting'
      ? 33
      : font.underline === 'doubleAccounting'
        ? 34
        : underline.indexOf(font.underline)
  const flags = Number(font.bold) | (font.italic ? 2 : 0) | (line === 0 ? 0 : 4) | (font.strike ? 8 : 0)
  return binaryRecord(
    0x2b,
    words(Math.round(font.size * 20), flags, font.bold ? 700 : 400, raised.indexOf(font.raised)),
    Uint8Array.of(line, 2, 0, 0),
    colorBytes(font.colour),
    Uint8Array.of(font.scheme === 'major' ? 1 : font.scheme === 'minor' ? 2 : 0),
    binaryString(font.name),
  )
}
export function binaryFill(body: Biff, note: (message: string) => void) {
  if (body.bytes.length < 68) invalidBinary('Truncated fill.')
  const pattern = fills[body.long(0)]
  if (pattern === undefined) {
    note('Unsupported fills were omitted.')
    return Fill.parse({ pattern: 'none' })
  }
  if (pattern === 'none' || pattern === 'gray125') return Fill.parse({ pattern })
  return Fill.parse({ pattern, colour: colour(body, 4), back: colour(body, 12) })
}
export function fillBytes(fill: Fill) {
  const pattern = fill.pattern === 'gradient' ? 'solid' : fill.pattern
  return binaryRecord(
    0x2d,
    long(fills.indexOf(pattern)),
    colorBytes(fill.colour),
    colorBytes(fill.back),
    new Uint8Array(48),
  )
}
export function binaryBorder(body: Biff) {
  if (body.bytes.length !== 51) invalidBinary('Invalid border.')
  function edge(offset: number) {
    const kind = lines[body.byte(offset)] ?? invalidBinary('Unknown line style.')
    return kind === 'none' ? undefined : { kind, colour: colour(body, offset + 2) }
  }
  const flags = body.byte(0)
  return Borders.parse({
    top: edge(1),
    bottom: edge(11),
    left: edge(21),
    right: edge(31),
    diagonal: edge(41),
    up: (flags & 2) !== 0,
    down: (flags & 1) !== 0,
  })
}
export function borderBytes(border: Borders) {
  const flag = (border.up === true ? 2 : 0) | (border.down === true ? 1 : 0)
  const edge = (line: Line | undefined) =>
    joinXls([words(lines.indexOf(line?.kind ?? 'none')), colorBytes(line?.colour)])
  return binaryRecord(
    0x2e,
    Uint8Array.of(flag),
    edge(border.top),
    edge(border.bottom),
    edge(border.left),
    edge(border.right),
    edge(border.diagonal),
  )
}
export function binaryAlignment(xf: Biff) {
  const flags = xf.word(12)
  return Alignment.parse({
    across: across[flags & 7],
    down: down[(flags >>> 3) & 7] ?? invalidBinary('Invalid alignment.'),
    wrap: (flags & 64) !== 0,
    shrink: (flags & 256) !== 0,
    indent: xf.byte(11),
    turn: xf.byte(10),
  })
}
export function alignmentFlags(a: Alignment) {
  return across.indexOf(a.across) | (down.indexOf(a.down) << 3) | (a.wrap ? 64 : 0) | (a.shrink ? 256 : 0)
}

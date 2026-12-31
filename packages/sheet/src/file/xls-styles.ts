import { ownData } from '@office/core'
import { FontChange } from '../model/cell.ts'
import { indexedColours } from '../model/indexed-colours.data.ts'
import { plainColour } from '../model/plain-colour.ts'
import { Alignment, Borders, CellStyle, Colour, Fill, Font, plainStyle } from '../model/style.ts'
import { across, down, fills, lines, raised, underline } from './binary-looks.data.ts'
import { builtInFormats } from './number-formats.data.ts'
import { badXls } from './xls-container.ts'
import type { Biff } from './xls-records.ts'
import { legacyTheme, type LegacyTheme } from './xls-theme.ts'
const readAlignment = ownData(Alignment)
const readFont = ownData(Font)
const readFontChange = ownData(FontChange)
const readCellStyle = ownData(CellStyle)
const readColour = ownData(Colour)
const readFill = ownData(Fill)
const readBorders = ownData(Borders)

interface Extra {
  readonly colours: ReadonlyMap<number, Colour>
  readonly scheme: 'major' | 'minor' | undefined
}
interface Side {
  readonly line: number
  readonly colour: Colour | undefined
}
const parts = { fore: 4, back: 5, top: 7, bottom: 8, left: 9, right: 10, diagonal: 11, text: 13, scheme: 14 } as const,
  coloured: ReadonlySet<number> = new Set([4, 5, 7, 8, 9, 10, 11, 13]),
  automatic = 0x7fff
const given = (name: string, value: unknown): Readonly<Record<string, unknown>> =>
  value === undefined ? {} : { [name]: value }
const hexAt = (body: Biff, at: number): string =>
  '#' +
  [0, 1, 2]
    .map((i) =>
      body
        .byte(at + i)
        .toString(16)
        .padStart(2, '0'),
    )
    .join('')
    .toUpperCase()
export const underlineOf = (code: number): string =>
  code === 33 ? 'singleAccounting' : code === 34 ? 'doubleAccounting' : (underline[code] ?? 'none')
export function sidesOf(first: number, second: number, colour: (index: number) => Colour | undefined) {
  const side = (line: number, index: number): Side => ({ line, colour: colour(index) })
  return {
    left: side(first & 15, (first >>> 16) & 127),
    right: side((first >>> 4) & 15, (first >>> 23) & 127),
    top: side((first >>> 8) & 15, second & 127),
    bottom: side((first >>> 12) & 15, (second >>> 7) & 127),
    diagonal: side((second >>> 21) & 15, (second >>> 14) & 127),
    down: (first & 0x40000000) !== 0,
    up: (first & 0x80000000) !== 0,
  }
}
export function bordersOf(sides: ReturnType<typeof sidesOf>): Borders {
  const drawn = (name: 'left' | 'right' | 'top' | 'bottom' | 'diagonal') => {
    const { line, colour } = sides[name],
      kind = lines[line] ?? 'none'
    return kind === 'none' ? {} : { [name]: { kind, ...given('colour', colour) } }
  }
  const diagonal = drawn('diagonal')
  return readBorders({
    ...drawn('left'),
    ...drawn('right'),
    ...drawn('top'),
    ...drawn('bottom'),
    ...diagonal,
    ...('diagonal' in diagonal ? { up: sides.up, down: sides.down } : {}),
  })
}
export function fillOf(pattern: number, fore: Colour | undefined, back: Colour | undefined): Fill {
  const kind = fills[pattern] ?? 'none'
  return readFill(
    kind === 'none' ? { pattern: kind } : { pattern: kind, ...given('colour', fore), ...given('back', back) },
  )
}

export class LegacyStyles {
  readonly #formats = new Map(builtInFormats)
  readonly #fonts: Biff[] = []
  readonly #styles: Biff[] = []
  readonly #extras = new Map<number, Extra>()
  readonly #palette: string[] = [...indexedColours]
  readonly #themeParts: Uint8Array[] = []
  readonly #made = new Map<number, CellStyle>()
  #theme: LegacyTheme | undefined
  readonly colour = (index: number): Colour | undefined => {
    if (index === 64 || index === 65) return readColour({ indexed: index })
    const rgb = this.#palette[index]
    return rgb === undefined ? undefined : readColour({ rgb })
  }
  take(type: number, body: Biff): void {
    if (type === 0x41e) this.#format(body)
    else if (type === 0x31) this.#fonts.push(body)
    else if (type === 0xe0) {
      if (this.#styles.length >= 4096) badXls('Too many cell styles.')
      this.#styles.push(body)
    } else if (type === 0x92) {
      const count = Math.min(body.word(0), 56, Math.floor((body.bytes.length - 2) / 4))
      for (let i = 0; i < count; i++) this.#palette[8 + i] = hexAt(body, 2 + 4 * i)
    } else if (type === 0x87d) this.#extra(body)
    else if (type === 0x896 || (type === 0x87f && this.#themeParts.length > 0))
      this.#themeParts.push(body.bytes.subarray(12))
  }
  get theme(): LegacyTheme {
    return (this.#theme ??= legacyTheme(this.#themeParts))
  }
  get normal(): CellStyle {
    const plain = plainStyle()
    return readCellStyle({ ...plain, font: this.#fontAt(0) ?? plain.font })
  }
  at(index: number): CellStyle {
    const known = this.#made.get(index)
    if (known !== undefined) return known
    const style = this.#read(this.#styles[index] ?? badXls('Unknown cell style.'), this.#extras.get(index))
    this.#made.set(index, style)
    return style
  }
  has(index: number): boolean {
    return this.#styles[index] !== undefined
  }
  isUsual(index: number): boolean {
    return JSON.stringify(this.at(index)) === JSON.stringify(this.normal)
  }
  hasFormatOf(index: number): boolean {
    const body = this.#styles[index]
    return body === undefined || this.#formats.has(body.word(2))
  }
  format(id: number): string | undefined {
    return this.#formats.get(id)
  }
  change(index: number): FontChange | undefined {
    const font = this.#fontAt(index)
    if (font === undefined) return undefined
    const { name, size, bold, italic, strike, raised: lift, underline: line, colour } = font
    return readFontChange({
      name,
      size,
      bold,
      italic,
      strike,
      underline: line.startsWith('double') ? 'double' : line === 'none' ? 'none' : 'single',
      raised: lift,
      ...given('colour', plainColour(colour, this.theme.theme)),
    })
  }
  #fontAt(index: number): Font | undefined {
    const body = this.#fonts[index > 4 ? index - 1 : index]
    return body === undefined ? undefined : this.#font(body)
  }
  #format(body: Biff): void {
    const wide = (body.byte(4) & 1) !== 0,
      length = body.word(2)
    if (5 + length * (wide ? 2 : 1) > body.bytes.length) return
    const format = body.text(5, length, wide)
    if (!format.isWellFormed() || format.length > 255) badXls('Invalid number format.')
    this.#formats.set(body.word(0), format)
  }
  #font(body: Biff): Font {
    const size = body.word(0) / 20,
      flags = body.word(2),
      index = body.word(4),
      name = body.text(16, body.byte(14), (body.byte(15) & 1) !== 0)
    return readFont({
      name: name.isWellFormed() && name !== '' ? name : 'Arial',
      size: size >= 1 && size <= 409 ? size : 10,
      bold: body.word(6) >= 600,
      italic: (flags & 2) !== 0,
      strike: (flags & 8) !== 0,
      underline: underlineOf(body.byte(10)),
      raised: raised[body.word(8)] ?? 'none',
      ...(index === automatic || index === 64 ? {} : given('colour', this.colour(index))),
    })
  }
  #extra(body: Biff): void {
    const colours = new Map<number, Colour>()
    let scheme: Extra['scheme'],
      at = 20
    for (let left = body.word(18); left > 0 && at + 4 <= body.bytes.length; left--) {
      const kind = body.word(at),
        length = body.word(at + 2)
      if (length < 4 || at + length > body.bytes.length) break
      if (coloured.has(kind) && length >= 12) {
        const found = closer(body, at + 4)
        if (found !== undefined) colours.set(kind, found)
      } else if (kind === parts.scheme && length >= 5) {
        const which = body.byte(at + 4)
        scheme = which === 1 ? 'major' : which === 2 ? 'minor' : undefined
      }
      at += length
    }
    this.#extras.set(body.word(14), { colours, scheme })
  }
  #read(body: Biff, extra: Extra | undefined): CellStyle {
    const plain = plainStyle(),
      format = this.#formats.get(body.word(2)),
      flags = body.word(4),
      own = this.#fontAt(body.word(0)) ?? this.normal.font,
      base = {
        ...plain,
        numberFormat: format === undefined || format === '' ? 'General' : format,
        locked: (flags & 1) !== 0,
        hidden: (flags & 2) !== 0,
        ...((flags & 8) === 0 ? {} : { quoted: true }),
        font: { ...own, ...given('colour', extra?.colours.get(parts.text)), ...given('scheme', extra?.scheme) },
      }
    if (body.bytes.length < 20) return readCellStyle(base)
    const aligned = body.word(6),
      indented = body.byte(8),
      sides = sidesOf(body.long(10), body.long(14), this.colour),
      shade = body.word(18),
      nearer = (part: Exclude<keyof typeof parts, 'scheme'>, colour: Colour | undefined) =>
        extra?.colours.get(parts[part]) ?? colour,
      edge = (part: 'left' | 'right' | 'top' | 'bottom' | 'diagonal') => ({
        ...sides[part],
        colour: nearer(part, sides[part].colour),
      })
    return readCellStyle({
      ...base,
      alignment: readAlignment({
        across: across[aligned & 7] ?? 'general',
        down: down[(aligned >>> 4) & 7] ?? 'bottom',
        wrap: (aligned & 8) !== 0,
        shrink: (indented & 16) !== 0,
        indent: indented & 15,
        turn: turned(body.byte(7)),
      }),
      borders: bordersOf({
        ...sides,
        left: edge('left'),
        right: edge('right'),
        top: edge('top'),
        bottom: edge('bottom'),
        diagonal: edge('diagonal'),
      }),
      fill: fillOf(
        body.long(14) >>> 26,
        nearer('fore', this.colour(shade & 127)),
        nearer('back', this.colour((shade >>> 7) & 127)),
      ),
    })
  }
}
const turned = (turn: number): number => (turn <= 180 || turn === 255 ? turn : 0)
function closer(body: Biff, at: number): Colour | undefined {
  const kind = body.word(at),
    raw = body.word(at + 2),
    tint = (raw > 32767 ? raw - 65536 : raw) / 32767
  if (kind === 2) return readColour({ rgb: hexAt(body, at + 4) })
  if (kind !== 3 || body.long(at + 4) > 11) return undefined
  return readColour({
    theme: body.long(at + 4),
    ...(raw === 0 ? {} : { tint: Math.max(-1, tint) }),
  })
}

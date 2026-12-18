import type { FontBook } from '../fonts/font-book.ts'
import type { FontKey, Glyph, Instruction, Matrix } from '../model/drawing.ts'
import { straight, tidy } from './affine.ts'
import type { Collected } from './collected.ts'
import { encodings, letterShares, twoByteSets, usualGlyphOrder } from './letter-shares.data.ts'

export type Decode = (bytes: Uint8Array, encoding: string) => string
export interface WordLook { readonly font: FontKey; readonly size: number; readonly underline: boolean; readonly strike: boolean; readonly colour: string; readonly opacity?: number }
export interface WordPlace { readonly matrix: Matrix; readonly across: 'left' | 'right' | 'centre'; readonly down: 'top' | 'baseline' | 'bottom'; readonly steps: readonly number[] | undefined }
export interface DrawnWords { readonly marks: readonly Instruction[]; readonly width: number; readonly left: number; readonly above: number; readonly below: number }
const nothing: DrawnWords = { marks: [], width: 0, left: 0, above: 0, below: 0 } as const
const firstLetter = 29

export class Words {
  readonly #fonts: FontBook
  readonly #decode: Decode
  readonly #out: Collected
  readonly #families = new Set<string>()
  readonly #missing = new Set<string>()
  constructor(fonts: FontBook, decode: Decode, out: Collected) { this.#fonts = fonts; this.#decode = decode; this.#out = out }
  get families(): readonly string[] { return [...this.#families] }
  readonly notes = (): readonly string[] => (this.#missing.size === 0 ? [] : [`No font we have can draw: ${[...this.#missing].slice(0, 12).join(' ')}`])
  readonly keyOf = (family: string, bold: boolean, italic: boolean): FontKey => {
    const name = family.replace(/^@/, '').trim(), key = { family: name === '' ? 'Arial' : name, bold, italic }
    this.#families.add(key.family)
    return key
  }
  readonly heightOf = (key: FontKey): number => { const { ascent, descent } = this.#fonts.face(key).metrics; return ascent + descent }
  readonly descentOf = (key: FontKey): number => this.#fonts.face(key).metrics.descent
  readonly usualWidth = (key: FontKey): number => letterShares.reduce((sum, [letter, share]) => sum + this.#fonts.width(letter, key) * share, 0) / letterShares.reduce((sum, [, share]) => sum + share, 0)
  readonly width = (text: string, key: FontKey): number => this.#fonts.width(text, key)
  readonly nameOf = (bytes: Uint8Array, charset: number): string => { const end = bytes.indexOf(0); return this.#decode(end < 0 ? bytes : bytes.subarray(0, end), encodings.get(charset) ?? 'windows-1252') }
  readonly textOf = (bytes: Uint8Array, charset: number, steps: readonly number[] | undefined): { readonly text: string; readonly steps: readonly number[] | undefined } => {
    if (charset === 2) return { text: Array.from(bytes, (b) => String.fromCharCode(b < 32 ? 32 : 0xf000 + b)).join(''), steps }
    const encoding = encodings.get(charset) ?? 'windows-1252', decode = (part: Uint8Array): string => this.#decode(part, encoding)
    if (!twoByteSets.has(charset)) return { text: decode(bytes), steps }
    let text = ''
    const widths: number[] = []
    for (let i = 0; i < bytes.length;) {
      const long = (bytes[i] ?? 0) >= 0x81 && !(charset === 128 && (bytes[i] ?? 0) >= 0xa0 && (bytes[i] ?? 0) <= 0xdf) && i + 1 < bytes.length ? 2 : 1, letter = decode(bytes.subarray(i, i + long)), step = (steps?.[i] ?? 0) + (long === 2 ? steps?.[i + 1] ?? 0 : 0)
      for (let n = 0; n < letter.length; n++) widths.push(n === 0 ? step : 0)
      text += letter
      i += long
    }
    return { text, steps: steps === undefined ? undefined : widths }
  }
  readonly fromGlyphs = (glyphs: readonly number[], family: string): string | undefined => {
    if (!usualGlyphOrder.has(family.trim().toLowerCase()) || glyphs.some((g) => g < 3 || g + firstLetter > 126)) { this.#out.note(`Words in ${family} that the metafile keeps as numbers of its font are not drawn`); return undefined }
    return glyphs.map((g) => String.fromCharCode(g + firstLetter)).join('')
  }
  readonly draw = (text: string, { font, size, underline, strike, colour, opacity }: WordLook, { matrix, across, down, steps }: WordPlace): DrawnWords => {
    if (text === '' || !(size > 0) || size > 1e5) return nothing
    const shown = text.slice(0, 32_000).replace(/[\r\n\t]/g, ' '), pieces = this.#fonts.shape(shown, font), starts: number[] = [], own = pieces.reduce((sum, p) => sum + p.glyphs.reduce((w, g) => w + g.advance, 0), 0) * size, missing = pieces.map((p) => p.missing).join(''), why = this.#fonts.note(font.family)
    if (missing !== '' && this.#missing.size < 12) for (const letter of shown) if (letter.trim() !== '' && missing.includes(letter.charAt(0))) this.#missing.add(letter)
    if (why !== undefined) this.#out.note(why)
    let sum = 0
    if (steps !== undefined) for (let i = 0; i < shown.length; i++) { starts.push(sum); sum += steps[i] ?? 0 }
    const width = steps === undefined ? own : sum, left = across === 'left' ? 0 : across === 'right' ? -width : -width / 2, { metrics } = this.#fonts.face(font), base = down === 'baseline' ? 0 : down === 'top' ? metrics.ascent * size : -metrics.descent * size
    const squeeze = steps !== undefined && width > 0 && own > width * 1.02 && this.#fonts.standIn(font.family).match === 'similar' ? Math.max(0.7, width / own) : 1
    const plain = straight(matrix) && Math.abs(matrix[0] - 1) < 1e-4 && Math.abs(matrix[3] - 1) < 1e-4 && squeeze === 1, right = plain ? matrix[4] : 0, below = plain ? matrix[5] : 0, marks: Instruction[] = []
    let pen = left
    for (const { face, glyphs: shaped } of pieces) {
      const glyphs: Glyph[] = [], first = shaped.reduce((least, g) => Math.min(least, g.from), Infinity)
      let seen = -1, end = first
      for (const g of shaped) {
        if (steps !== undefined && g.from !== seen) pen = left + (starts[g.from] ?? sum)
        glyphs.push({ id: g.id, x: tidy((pen + g.right * size * squeeze + right) / squeeze), y: tidy(base - g.up * size + below), advance: g.advance * size, from: g.from - first })
        pen += g.advance * size * squeeze
        seen = g.from
        end = Math.max(end, g.from + 1)
      }
      const words = shown.slice(first, end)
      if (words.trim() !== '') marks.push({ kind: 'glyphs', font: face.key, size, colour, ...(opacity === undefined ? {} : { opacity }), text: words, glyphs })
    }
    const bar = (top: number, thick: number): void => { const x = (left + right) / squeeze, y = base + below + top; marks.push({ kind: 'path', path: `M${tidy(x)} ${tidy(y)}H${tidy(x + width / squeeze)}V${tidy(y + thick)}H${tidy(x)}Z`, fill: { kind: 'solid', colour, ...(opacity === undefined ? {} : { opacity }) } }) }
    if (underline && width > 0) bar(metrics.underline.down * size, metrics.underline.thick * size)
    if (strike && width > 0) bar(-metrics.strike.up * size, metrics.strike.thick * size)
    const [a, b, c, d, e, f] = matrix
    return { marks: plain || marks.length === 0 ? marks : [{ kind: 'group', matrix: [a * squeeze, b * squeeze, c, d, e, f], inside: marks }], width, left, above: base - metrics.ascent * size, below: base + metrics.descent * size }
  }
}

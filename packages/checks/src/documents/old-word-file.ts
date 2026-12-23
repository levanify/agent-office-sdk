import { Buffer } from 'node:buffer'
import { oldStorage, type StoredPart } from './old-storage.ts'

export type Property = readonly [code: number, ...value: readonly number[]]
export interface OldRun {
  readonly text: string
  readonly look?: readonly Property[]
}
export interface OldParagraph {
  readonly runs: readonly (OldRun | string)[]
  readonly look?: readonly Property[]
  readonly style?: number
  readonly ends?: string
}
export type OldStory = readonly OldParagraph[]
export const short = (value: number): readonly number[] => [value & 255, (value >> 8) & 255]
export const long = (value: number): readonly number[] => [...short(value), ...short(value >> 16)]
const bytes = (...values: readonly number[]): Buffer => Buffer.from(values.map((v) => v & 255)),
  wide = (text: string): Buffer => Buffer.from(text, 'utf16le'),
  properties = (all: readonly Property[] = []): Buffer =>
    Buffer.concat(all.map(([code, ...value]) => bytes(...short(code), ...value)))
interface Laid {
  readonly from: number
  readonly to: number
  readonly told: Buffer
}
function formattedPages(all: readonly Laid[], extra: number): readonly Buffer[] {
  const pages: Buffer[] = [],
    starts: number[] = []
  for (let at = 0; at < all.length;) {
    const page = Buffer.alloc(512)
    let count = 0,
      free = 511
    while (at + count < all.length) {
      const one = all[at + count],
        size = one === undefined || one.told.length === 0 ? 0 : one.told.length + (one.told.length % 2),
        next = free - size - ((free - size) % 2)
      if (one === undefined || next < (count + 2) * 4 + (count + 1) * extra) break
      free = next
      if (size > 0) one.told.copy(page, free)
      count++
      starts.push(size === 0 ? 0 : free / 2)
    }
    const mine = all.slice(at, at + count),
      seats = starts.slice(-count)
    page.fill(0, 0, 4 * (count + 1) + extra * count)
    mine.forEach(({ from, to }, i) => {
      page.writeUInt32LE(from, 4 * i)
      page.writeUInt32LE(to, 4 * i + 4)
      page.writeUInt8(seats[i] ?? 0, 4 * (count + 1) + extra * i)
    })
    page.writeUInt8(count, 511)
    pages.push(page)
    at += count
  }
  return pages
}
export interface OldStyleSaid {
  readonly name: string
  readonly kind: 1 | 2
  readonly paragraph?: readonly Property[]
  readonly run?: readonly Property[]
}
function styleSheet(styles: readonly (OldStyleSaid | undefined)[]): Buffer {
  const head = bytes(...[styles.length, 10, 1, 91, 15, 0, 0, 0, 0].flatMap(short))
  const upx = (part: Buffer): Buffer =>
    Buffer.concat([bytes(...short(part.length)), part, Buffer.alloc(part.length % 2)])
  return Buffer.concat([
    bytes(...short(head.length)),
    head,
    ...styles.map((style) => {
      if (style === undefined) return bytes(0, 0)
      const parts =
          style.kind === 1
            ? [upx(Buffer.concat([bytes(0, 0), properties(style.paragraph)])), upx(properties(style.run))]
            : [upx(properties(style.run))],
        body = Buffer.concat([
          bytes(...short(0), ...short((0xfff << 4) | style.kind), ...short((0 << 4) | parts.length), 0, 0, 0, 0),
          bytes(...short(style.name.length)),
          wide(`${style.name}\0`),
          ...parts,
        ])
      return Buffer.concat([bytes(...short(body.length)), body])
    }),
  ])
}
export const oldFonts = (names: readonly string[]): Buffer =>
  Buffer.concat([
    bytes(...short(names.length), 0, 0),
    ...names.map((name) => Buffer.concat([bytes(39 + 2 * name.length + 2), Buffer.alloc(39), wide(`${name}\0`)])),
  ])
export const oldWords = (words: readonly string[], extra: readonly Buffer[] = []): Buffer =>
  Buffer.concat([
    bytes(255, 255, ...short(words.length), ...short(extra[0]?.length ?? 0)),
    ...words.map((word, i) => Buffer.concat([bytes(...short(word.length)), wide(word), extra[i] ?? Buffer.alloc(0)])),
  ])
export const oldPlex = (at: readonly number[], data: readonly Buffer[] = []): Buffer =>
  Buffer.concat([...at.map((n) => bytes(...long(n))), ...data])
export interface OldWord {
  readonly stories: Readonly<
    Partial<Record<'text' | 'footnotes' | 'headers' | 'comments' | 'textBoxes' | 'headerTextBoxes', OldStory>>
  >
  readonly styles: readonly (OldStyleSaid | undefined)[]
  readonly fonts: readonly string[]
  readonly sections: readonly { readonly to: number; readonly look: readonly Property[] }[]
  readonly tables: ReadonlyMap<number, Buffer>
  readonly afterTables?: ReadonlyMap<number, Buffer>
  readonly data?: Buffer
  readonly more?: readonly StoredPart[]
  readonly version?: number
  readonly flags?: number
}
export const lengthOf = (story: OldStory = []): number =>
  story.reduce(
    (sum, { runs, ends = '\r' }) =>
      sum + ends.length + runs.reduce((n, r) => n + (typeof r === 'string' ? r : r.text).length, 0),
    0,
  )
const inOrder = [
  'text',
  'footnotes',
  'headers',
  'macros',
  'comments',
  'endnotes',
  'textBoxes',
  'headerTextBoxes',
] as const
export function oldWordFile(word: OldWord): Buffer {
  const runs: Laid[] = [],
    paragraphs: Laid[] = [],
    pieces: Buffer[] = [],
    places: number[] = [0],
    words: Buffer[] = [],
    lengths = inOrder.map((name) => (name === 'macros' || name === 'endnotes' ? 0 : lengthOf(word.stories[name]))),
    extra = lengths.slice(1).some((n) => n > 0) ? [{ runs: [], ends: '\r' }] : [],
    all: OldStory = [
      ...(['text', 'footnotes', 'headers', 'comments', 'textBoxes', 'headerTextBoxes'] as const).flatMap(
        (name) => word.stories[name] ?? [],
      ),
      ...extra,
    ]
  let at = 2048,
    letter = 0
  for (const { runs: said, look, style = 0, ends = '\r' } of all) {
    const parts = said.map((r) =>
        typeof r === 'string' ? { text: r, look: undefined } : { text: r.text, look: r.look },
      ),
      last = parts.at(-1),
      whole = [...parts.slice(0, -1), { text: (last?.text ?? '') + ends, look: last?.look }],
      text = whole.map((p) => p.text).join(''),
      isNarrow = !/[^\0-\x7f\xa0-\xff]/.test(text),
      width = isNarrow ? 1 : 2,
      from = at
    for (const part of whole) {
      const next = at + part.text.length * width,
        told = properties(part.look)
      runs.push({ from: at, to: next, told: told.length === 0 ? told : Buffer.concat([bytes(told.length), told]) })
      at = next
    }
    const told = Buffer.concat([bytes(...short(style)), properties(look)]),
      even = Buffer.concat([told, Buffer.alloc(told.length % 2)])
    paragraphs.push({ from, to: at, told: Buffer.concat([bytes(0, even.length / 2), even]) })
    words.push(isNarrow ? Buffer.from(text, 'latin1') : wide(text))
    pieces.push(bytes(0, 0, ...long(isNarrow ? (from * 2) | 0x40000000 : from), 0, 0))
    letter += text.length
    places.push(letter)
    if (at % 2 === 1) {
      words.push(Buffer.alloc(1))
      at++
    }
  }
  const text = Buffer.concat(words),
    padded = Buffer.concat([text, Buffer.alloc((512 - (text.length % 512)) % 512)]),
    runPages = formattedPages(runs, 1),
    paragraphPages = formattedPages(paragraphs, 13),
    firstPage = (2048 + padded.length) / 512
  const pagePlex = (pages: readonly Buffer[], first: number, laid: readonly Laid[]): Buffer =>
    oldPlex(
      [...pages.map((page) => page.readUInt32LE(0)), laid.at(-1)?.to ?? 0],
      pages.map((_, i) => bytes(...long(first + i))),
    )
  let end = 2048 + padded.length + 512 * (runPages.length + paragraphPages.length)
  const sectionLooks = word.sections.map(({ look }) => {
      const told = properties(look),
        body = Buffer.concat([bytes(...short(told.length)), told, Buffer.alloc(told.length % 2)]),
        from = end
      end += body.length
      return { from, body }
    }),
    clx = oldPlex(places, pieces)
  const tables = new Map<number, Buffer>([
    [1, styleSheet(word.styles)],
    [
      6,
      oldPlex(
        [0, ...word.sections.map((s) => s.to)],
        sectionLooks.map(({ from }) => bytes(0, 0, ...long(from), 0, 0, 255, 255, 255, 255)),
      ),
    ],
    [12, pagePlex(runPages, firstPage, runs)],
    [13, pagePlex(paragraphPages, firstPage + runPages.length, paragraphs)],
    [15, oldFonts(word.fonts)],
    [33, Buffer.concat([bytes(2, ...long(clx.length)), clx])],
    ...word.tables,
  ])
  const head = Buffer.alloc(2048),
    table: Buffer[] = []
  let tableAt = 0
  const put = (part: Buffer): number => {
    const from = tableAt
    table.push(part)
    tableAt += part.length
    return from
  }
  head.writeUInt16LE(0xa5ec, 0)
  head.writeUInt16LE(word.version ?? 0xc1, 2)
  head.writeUInt16LE(0x0200 | (word.flags ?? 0), 10)
  head.writeUInt16LE(14, 32)
  head.writeUInt16LE(22, 62)
  head.writeUInt32LE(end, 64)
  lengths.forEach((n, i) => head.writeUInt32LE(n, 76 + 4 * i))
  head.writeUInt16LE(93, 152)
  for (const [index, part] of tables) {
    head.writeUInt32LE(put(part), 154 + 8 * index)
    head.writeUInt32LE(part.length, 158 + 8 * index)
    const after = word.afterTables?.get(index)
    if (after !== undefined) put(after)
  }
  return oldStorage([
    {
      name: 'WordDocument',
      bytes: Buffer.concat([head, padded, ...runPages, ...paragraphPages, ...sectionLooks.map((s) => s.body)]),
    },
    { name: '1Table', bytes: Buffer.concat(table) },
    ...(word.data === undefined ? [] : [{ name: 'Data', bytes: word.data }]),
    ...(word.more ?? []),
  ])
}

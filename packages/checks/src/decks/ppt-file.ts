import { flatCompound } from '../engines/compound-bytes.ts'

export type Piece = Uint8Array
export const long = (...all: readonly number[]): Piece => {
  const out = Buffer.alloc(all.length * 4)
  all.forEach((n, i) => out.writeUInt32LE(n >>> 0, i * 4))
  return out
}
export const short = (...all: readonly number[]): Piece => {
  const out = Buffer.alloc(all.length * 2)
  all.forEach((n, i) => out.writeUInt16LE(n & 0xffff, i * 2))
  return out
}
export const wide = (text: string): Piece => Buffer.from(text, 'utf16le')
export const record = (type: number, body: readonly Piece[], instance = 0, version = 0): Piece => {
  const inside = Buffer.concat(body)
  return Buffer.concat([short((instance << 4) | version, type), long(inside.length), inside])
}
export const holding = (type: number, inside: readonly Piece[], instance = 0): Piece =>
  record(type, inside, instance, 0xf)

export interface OldBox {
  readonly kind: number
  readonly place: readonly [left: number, top: number, right: number, bottom: number]
  readonly looks?: readonly (readonly [id: number, value: number])[]
  readonly placeholder?: number
  readonly text?: {
    readonly type: number
    readonly words: string
    readonly styles?: Piece
    readonly link?: readonly [number, number]
  }
}
export interface OldFile {
  readonly slides: readonly { readonly boxes: readonly OldBox[]; readonly notes?: string; readonly hidden?: boolean }[]
  readonly master?: readonly OldBox[]
  readonly link?: string
  readonly film?: boolean
  readonly password?: boolean
}
export const boldRed = (bold: number, rest: number): Piece =>
  Buffer.concat([
    long(bold + rest + 1),
    short(0),
    long(0x800),
    short(1),
    long(bold, 0x60001),
    short(1, 28),
    Buffer.from([255, 0, 0, 0xfe]),
    long(rest + 1, 0),
  ])
export function shape({ kind, place, looks = [], placeholder, text }: OldBox, number: number): Piece {
  const [left, top, right, bottom] = place
  return holding(0xf004, [
    record(0xf00a, [long(number, 0xa00)], kind, 2),
    record(
      0xf00b,
      looks.map(([id, value]) => Buffer.concat([short(id), long(value)])),
      looks.length,
      3,
    ),
    record(0xf010, [short(top, left, right, bottom)]),
    ...(placeholder === undefined
      ? []
      : [holding(0xf011, [record(3_011, [long(0), Buffer.from([placeholder, 0, 0, 0])])])]),
    ...(text === undefined
      ? []
      : [
          holding(0xf00d, [
            record(3_999, [long(text.type)]),
            record(4_000, [wide(text.words)]),
            ...(text.styles === undefined ? [] : [record(4_001, [text.styles])]),
            ...(text.link === undefined
              ? []
              : [
                  holding(4_082, [record(4_083, [long(0, 1), Buffer.from([4, 0, 0, 0, 8, 0, 0, 0])])]),
                  record(4_063, [long(...text.link)]),
                ]),
          ]),
        ]),
  ])
}
export const drawing = (boxes: readonly OldBox[], seed: number, more: readonly Piece[] = []): Piece =>
  holding(1_036, [
    holding(0xf002, [
      holding(0xf003, [
        holding(0xf004, [record(0xf009, [long(0, 0, 0, 0)], 0, 1), record(0xf00a, [long(seed, 5)], 0, 2)]),
        ...boxes.map((box, i) => shape(box, seed + 1 + i)),
        ...more,
      ]),
    ]),
  ])
const scheme = record(2_032, [long(0xffffff, 0x000000, 0x808080, 0x000000, 0xcc9900, 0x993333, 0xff0000, 0x800080)], 1)
export const listed = (instance: number, all: readonly (readonly [part: number, number: number])[]): Piece =>
  holding(
    4_080,
    all.map(([part, number]) => record(1_011, [long(part, 0, 0, number, 0)])),
    instance,
  )
export const slideSettings = (master: number, notes: number): Piece =>
  record(1_007, [long(0, 0, 0, master, notes), short(7, 0)], 0, 2)

const size = record(1_001, [long(5_760, 4_320, 4_320, 5_760, 1, 1, 0, 0), short(1, 0), long(0)], 0, 1)
interface Packing {
  readonly password?: boolean
  readonly pictures?: Piece
  readonly before?: (at: number) => number
  readonly places?: (places: readonly number[]) => readonly number[]
}
export function streamsOf(
  all: readonly Piece[],
  { password = false, pictures, before = () => 0, places: moved = (same) => same }: Packing = {},
): ReadonlyMap<string, Uint8Array> {
  const places: number[] = []
  let at = 0
  for (const part of all) {
    places.push(at)
    at += part.length
  }
  const directory = record(
      6_002,
      Array.from({ length: Math.ceil(places.length / 4_000) }, (_, i) => {
        const some = moved(places).slice(i * 4_000, (i + 1) * 4_000)
        return long((some.length << 20) | (1 + i * 4_000), ...some)
      }),
    ),
    end = at + directory.length,
    edit = record(4_085, [long(0, 0, before(end), at, 1, all.length, 1, ...(password ? [1] : []))])
  return new Map([
    ['Current User', record(4_086, [long(0x14, password ? 0xf3d1c4df : 0xe391c05f, end), short(0, 0x3f4, 0x103)])],
    ['PowerPoint Document', Buffer.concat([...all, directory, edit])],
    ...(pictures === undefined ? [] : [['Pictures', pictures] as const]),
  ])
}
export const packed = (all: readonly Piece[], packing: Packing = {}): Uint8Array =>
  new Uint8Array(flatCompound(streamsOf(all, packing)))
export const documentOf = (more: readonly Piece[]): Piece => holding(1_000, [size, ...more])
export function oldFile({ slides, master = [], link, film = false, password = false }: OldFile): Uint8Array {
  const top = 0x80000001,
    parts: Piece[] = [
      holding(1_016, [slideSettings(0, 0), drawing(master, 1_024), scheme]),
      ...slides.map(({ boxes, hidden = false }, i) =>
        holding(1_006, [
          slideSettings(top, 1 + i),
          ...(hidden ? [record(1_017, [long(0, 0), Buffer.from([0, 0]), short(4, 0, 0)])] : []),
          drawing(boxes, 2_048 + i * 1_024),
          scheme,
        ]),
      ),
      ...slides.map(({ notes = '' }) =>
        holding(1_008, [
          drawing([{ kind: 1, place: [0, 0, 100, 100], placeholder: 0x0c, text: { type: 2, words: notes } }], 9_216),
        ]),
      ),
    ],
    first = 2
  const document = holding(1_000, [
    size,
    ...(link === undefined && !film
      ? []
      : [
          holding(1_033, [
            record(1_034, [long(1)]),
            ...(link === undefined
              ? []
              : [holding(4_055, [record(4_051, [long(1)]), record(4_026, [wide(link)], 1)])]),
            ...(film ? [holding(4_102, [])] : []),
          ]),
        ]),
    holding(1_010, [holding(2_005, [record(4_023, [wide('Arial'.padEnd(32, '\0')), Buffer.alloc(4)])])]),
    listed(1, [[first, top]]),
    listed(
      0,
      slides.map((_, i) => [first + 1 + i, 256 + i]),
    ),
    listed(
      2,
      slides.map((_, i) => [first + 1 + slides.length + i, 1 + i]),
    ),
  ])
  return packed([document, ...parts], { password })
}
export const olderFile = (): Uint8Array => flatCompound(new Map([['PP40', Buffer.alloc(64)]]))

import { deflated } from '@office/ooxml'
import { Bytes, four, two, type Codes } from './bytes.ts'

export interface PlacedPicture {
  readonly bytes: Uint8Array
  readonly type: string
  readonly width: number
  readonly height: number
  readonly crop: { readonly left: number; readonly top: number; readonly right: number; readonly bottom: number }
  readonly words: string
}
interface Kind {
  readonly record: number
  readonly mark: number
  readonly store: number
  readonly packed: boolean
}
const kinds: ReadonlyMap<string, Kind> = new Map([
  ['image/png', { record: 0xf01e, mark: 0x6e0, store: 6, packed: false }],
  ['image/jpeg', { record: 0xf01d, mark: 0x46a, store: 5, packed: false }],
  ['image/jpg', { record: 0xf01d, mark: 0x46a, store: 5, packed: false }],
  ['image/bmp', { record: 0xf01f, mark: 0x7a8, store: 7, packed: false }],
  ['image/tiff', { record: 0xf029, mark: 0x6e4, store: 17, packed: false }],
  ['image/x-emf', { record: 0xf01a, mark: 0x3d4, store: 2, packed: true }],
  ['image/emf', { record: 0xf01a, mark: 0x3d4, store: 2, packed: true }],
  ['image/x-wmf', { record: 0xf01b, mark: 0x216, store: 3, packed: true }],
  ['image/wmf', { record: 0xf01b, mark: 0x216, store: 3, packed: true }],
])
export const isStorable = (type: string): boolean => kinds.has(type.toLowerCase())
const twipsMost = 31_680,
  emuPerTwip = 635
function record(kind: number, extra: number, version: number, body: Uint8Array): Uint8Array {
  return new Bytes()
    .word(version | (extra << 4))
    .word(kind)
    .long(body.length)
    .add(body)
    .done()
}
const joined = (...parts: readonly (Uint8Array | Codes)[]): Uint8Array => {
  const out = new Bytes()
  for (const part of parts) out.add(part)
  return out.done()
}
function markOf(bytes: Uint8Array): Codes {
  const out = Array.from({ length: 16 }, () => 0)
  bytes.forEach((byte, i) => {
    const at = i % 16
    out[at] = ((out[at] ?? 0) * 31 + byte + i) & 255
  })
  return out
}
function storedPicture({ bytes, type, width, height }: PlacedPicture, kind: Kind): Uint8Array {
  const mark = markOf(bytes),
    bare = type.includes('bmp') ? bytes.subarray(14) : withoutPlacing(bytes, type),
    body = kind.packed
      ? joined(
          mark,
          new Bytes()
            .long(bare.length)
            .long(0)
            .long(0)
            .long(Math.round((width * 2540) / 1440))
            .long(Math.round((height * 2540) / 1440))
            .long(width * emuPerTwip)
            .long(height * emuPerTwip)
            .done(),
          packed(bare),
        )
      : joined(mark, [255], bare),
    inside = record(kind.record, kind.mark, 0, body)
  return record(
    0xf007,
    kind.store,
    2,
    joined([kind.store, kind.store], mark, two(255), four(inside.length), four(1), four(0), [0, 0, 0, 0], inside),
  )
}
function packed(bytes: Uint8Array): Uint8Array {
  const small = deflated(bytes)
  return joined(four(small.length), [0, 254], small)
}
const withoutPlacing = (bytes: Uint8Array, type: string): Uint8Array =>
  type.includes('wmf') && bytes[0] === 0xd7 && bytes[1] === 0xcd ? bytes.subarray(22) : bytes
export function pictureData(picture: PlacedPicture, number: number): Uint8Array | undefined {
  const kind = kinds.get(picture.type.toLowerCase())
  if (kind === undefined) return undefined
  const { crop, words } = picture,
    text = joined(new Bytes().text(`${words.slice(0, 250)}\0`).done()),
    cut = (share: number): Codes => four(Math.round(share * 65_536)),
    settings: readonly (readonly [number, Codes])[] = [
      ...(
        [
          [0x0100, crop.top],
          [0x0101, crop.bottom],
          [0x0102, crop.left],
          [0x0103, crop.right],
        ] as const
      ).flatMap(([id, share]) => (share === 0 ? [] : [[id, cut(share)] as const])),
      [0x4104, four(1)],
      [0x01bf, four(0x00100000)],
      [0x01ff, four(0x00080000)],
      ...(words === '' ? [] : [[0xc381, four(text.length)] as const]),
    ],
    shape = record(
      0xf004,
      0,
      15,
      joined(
        record(0xf00a, 75, 2, joined(four(1024 + number), four(0x0a00))),
        record(
          0xf00b,
          settings.length,
          3,
          joined(...settings.flatMap(([id, value]) => [two(id), value]), words === '' ? [] : text),
        ),
      ),
    ),
    width = Math.max(1, Math.min(twipsMost, Math.round(picture.width))),
    height = Math.max(1, Math.min(twipsMost, Math.round(picture.height))),
    stored = storedPicture({ ...picture, width, height }, kind),
    out = new Bytes()
      .long(68 + shape.length + stored.length)
      .word(68)
      .word(100)
      .word(0)
      .word(0)
      .word(0)
      .fillTo(28)
  out.word(width).word(height).word(1000).word(1000).fillTo(68)
  return out.add(shape).add(stored).done()
}

import { inflated } from '@office/ooxml'
import type { OldFile } from './file-head.ts'
import { drawnKinds, recordAt, recordsIn, type DrawnRecord } from './drawn-records.ts'
import type { ReadingRoom } from './reading-room.ts'
import type { Stream } from './stream.ts'

export interface StoredPicture {
  readonly bytes: Uint8Array
  readonly ending: string
  readonly type: string
}
interface Kind {
  readonly ending: string
  readonly type: string
  readonly twoMarks: readonly number[]
  readonly packed: boolean
}
const kinds: ReadonlyMap<number, Kind> = new Map([
  [0xf01a, { ending: 'emf', type: 'image/x-emf', twoMarks: [0x3d5], packed: true }],
  [0xf01b, { ending: 'wmf', type: 'image/x-wmf', twoMarks: [0x217], packed: true }],
  [0xf01d, { ending: 'jpeg', type: 'image/jpeg', twoMarks: [0x46b, 0x6e3], packed: false }],
  [0xf01e, { ending: 'png', type: 'image/png', twoMarks: [0x6e1], packed: false }],
  [0xf01f, { ending: 'bmp', type: 'image/bmp', twoMarks: [0x7a9], packed: false }],
  [0xf029, { ending: 'tiff', type: 'image/tiff', twoMarks: [0x6e5], packed: false }],
  [0xf02a, { ending: 'jpeg', type: 'image/jpeg', twoMarks: [0x46b, 0x6e3], packed: false }],
])
const mostUnpacked = 64 * 1024 * 1024
function withBitmapHead(body: Uint8Array): Uint8Array | undefined {
  if (body.length < 40) return undefined
  const view = new DataView(body.buffer, body.byteOffset, body.byteLength),
    head = view.getUint32(0, true),
    depth = view.getUint16(14, true),
    masks = view.getUint32(16, true) === 3 && head === 40 ? 12 : 0,
    colours = view.getUint32(32, true),
    palette = depth <= 8 ? (colours === 0 ? 1 << depth : Math.min(colours, 256)) : 0
  const out = new Uint8Array(14 + body.length),
    made = new DataView(out.buffer)
  made.setUint16(0, 0x4d42, true)
  made.setUint32(2, out.length, true)
  made.setUint32(10, 14 + head + masks + 4 * palette, true)
  out.set(body, 14)
  return out
}
function withPlacing(body: Uint8Array, bounds: Stream): Uint8Array {
  if (body[0] === 0xd7 && body[1] === 0xcd) return body
  const out = new Uint8Array(22 + body.length),
    view = new DataView(out.buffer)
  view.setUint32(0, 0x9ac6cdd7, true)
  for (let i = 0; i < 4; i++) view.setInt16(6 + 2 * i, Math.max(-32768, Math.min(32767, bounds.integer(4 * i))), true)
  view.setUint16(14, 1440, true)
  let sum = 0
  for (let i = 0; i < 20; i += 2) sum ^= view.getUint16(i, true)
  view.setUint16(20, sum, true)
  out.set(body, 22)
  return out
}
function pictureIn({ kind, extra, body }: DrawnRecord, room: ReadingRoom): StoredPicture | undefined {
  const about = kinds.get(kind)
  if (about === undefined) return undefined
  const from = about.twoMarks.includes(extra) ? 32 : 16,
    { ending, type } = about
  if (!about.packed) {
    if (!body.holds(from + 1, 1)) return undefined
    const { bytes } = body.part(from + 1, body.length - from - 1),
      whole = ending === 'bmp' ? withBitmapHead(bytes) : bytes
    room.picture(bytes.length)
    return whole === undefined ? undefined : { bytes: whole, ending, type }
  }
  if (!body.holds(from, 34)) return undefined
  const size = body.long(from),
    isPacked = body.byte(from + 32) === 0,
    packed = body.part(from + 34, Math.min(body.long(from + 28), body.length - from - 34)).bytes
  if (isPacked && size > mostUnpacked) return undefined
  room.picture(isPacked ? size : packed.length)
  const plain = isPacked ? inflated(packed, size) : packed
  if (plain === undefined) return undefined
  return { bytes: ending === 'wmf' ? withPlacing(plain, body.part(from + 4, 16)) : plain, ending, type }
}
function firstPicture(records: readonly DrawnRecord[], file: OldFile): StoredPicture | undefined {
  for (const record of records) {
    const found = record.kind === drawnKinds.stored ? storedIn(record.body, file) : pictureIn(record, file.room)
    if (found !== undefined) return found
  }
  return undefined
}
function storedIn(body: Stream, file: OldFile): StoredPicture | undefined {
  if (!body.holds(0, 36)) return undefined
  const from = 36 + body.byte(33),
    here = recordAt(body, from),
    inside = here === undefined ? undefined : pictureIn(here, file.room)
  if (inside !== undefined) return inside
  const at = body.long(28),
    away = at === 0xffffffff ? undefined : recordAt(file.main, at)
  return away === undefined ? undefined : pictureIn(away, file.room)
}
export class PictureStore {
  readonly #file: OldFile
  readonly #entries: readonly DrawnRecord[]
  readonly #known = new Map<number, StoredPicture | undefined>()
  readonly #inline = new Map<number, StoredPicture | undefined>()
  constructor(file: OldFile, folder: Stream | undefined) {
    this.#file = file
    this.#entries =
      folder === undefined
        ? []
        : recordsIn(folder)
            .filter((r) => r.kind === drawnKinds.store)
            .flatMap((r) => recordsIn(r.body))
  }
  inline(at: number, records: Stream): StoredPicture | undefined {
    if (!this.#inline.has(at)) this.#inline.set(at, firstPicture(recordsIn(records), this.#file))
    return this.#inline.get(at)
  }
  at(number: number): StoredPicture | undefined {
    if (!this.#known.has(number)) {
      const entry = this.#entries[number - 1]
      this.#known.set(number, entry === undefined ? undefined : firstPicture([entry], this.#file))
    }
    return this.#known.get(number)
  }
}

import { inflated, NotAnOfficeFile } from '@office/ooxml'
import { bytesOf, recordAt, type OldRecord, damaged } from './ppt-records.ts'

export interface OldPicture {
  readonly bytes: Uint8Array
  readonly ending: 'png' | 'jpeg' | 'bmp' | 'tiff' | 'emf' | 'wmf'
}
interface Kind {
  readonly ending: OldPicture['ending']
  readonly twice: readonly number[]
}
const kinds: ReadonlyMap<number, Kind> = new Map<number, Kind>([
  [0xf01a, { ending: 'emf', twice: [0x3d5] }],
  [0xf01b, { ending: 'wmf', twice: [0x217] }],
  [0xf01d, { ending: 'jpeg', twice: [0x46b, 0x6e3] }],
  [0xf01e, { ending: 'png', twice: [0x6e1] }],
  [0xf01f, { ending: 'bmp', twice: [0x7a9] }],
  [0xf029, { ending: 'tiff', twice: [0x6e5] }],
  [0xf02a, { ending: 'jpeg', twice: [0x46b, 0x6e3] }],
])
const mostBytes = 64 * 1024 * 1024,
  mostInAll = 256 * 1024 * 1024,
  mostTimes = 1_040
function joined(...parts: readonly Uint8Array[]): Uint8Array {
  const all = new Uint8Array(parts.reduce((sum, p) => sum + p.length, 0))
  let at = 0
  for (const part of parts) {
    all.set(part, at)
    at += part.length
  }
  return all
}
function bitmap(bytes: Uint8Array): Uint8Array {
  if (bytes[0] === 0x42 && bytes[1] === 0x4d) return bytes
  const from = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength),
    head = new DataView(new ArrayBuffer(14))
  if (bytes.length < 40) throw damaged('A picture ends too early')
  const size = from.getUint32(0, true),
    depth = from.getUint16(14, true),
    masks = from.getUint32(16, true) === 3 && size === 40 ? 12 : 0,
    named = from.getUint32(32, true),
    colours = named === 0 && depth <= 8 ? 1 << depth : named
  head.setUint16(0, 0x4d42, true)
  head.setUint32(2, 14 + bytes.length, true)
  head.setUint32(10, 14 + size + masks + colours * 4, true)
  return joined(new Uint8Array(head.buffer), bytes)
}
function placeable(bytes: Uint8Array, bounds: DataView): Uint8Array {
  if (bytes[0] === 0xd7 && bytes[1] === 0xcd) return bytes
  const head = new DataView(new ArrayBuffer(22)),
    [left, top, right, bottom] = [0, 4, 8, 12].map((at) => bounds.getInt32(at, true)),
    [wide, high] = [bounds.getInt32(16, true), bounds.getInt32(20, true)],
    across = Math.abs((right ?? 0) - (left ?? 0)),
    inch = wide > 0 ? Math.round((across * 914_400) / wide) : 1_440
  head.setUint32(0, 0x9ac6cdd7, true)
  for (const [i, n] of [left ?? 0, top ?? 0, right ?? 0, bottom ?? 0].entries())
    head.setInt16(6 + i * 2, Math.max(-32_768, Math.min(32_767, n)), true)
  head.setUint16(14, high === 0 ? 1_440 : Math.max(1, Math.min(65_535, inch)), true)
  let sum = 0
  for (let at = 0; at < 20; at += 2) sum ^= head.getUint16(at, true)
  head.setUint16(20, sum, true)
  return joined(new Uint8Array(head.buffer), bytes)
}

const placeOf = ({ data }: OldRecord): number | undefined =>
  data.byteLength >= 44 ? undefined : data.getUint32(28, true)
function pictureAt(entry: OldRecord, store: Uint8Array): OldPicture | undefined {
  const at = placeOf(entry),
    data = new DataView(store.buffer, store.byteOffset, store.byteLength)
  if (at !== undefined && (at === 0xffffffff || at + 8 > store.length)) return undefined
  const record = at === undefined ? recordAt(entry.data, 36) : recordAt(data, at),
    kind = kinds.get(record.type)
  if (kind === undefined) return undefined
  const from = kind.twice.includes(record.instance) ? 32 : 16,
    all = bytesOf(record)
  if (kind.ending !== 'emf' && kind.ending !== 'wmf') {
    const bytes = all.slice(from + 1)
    return bytes.length === 0
      ? undefined
      : { ending: kind.ending, bytes: kind.ending === 'bmp' ? bitmap(bytes) : bytes }
  }
  if (all.length < from + 34) return undefined
  const size = record.data.getUint32(from, true),
    packed = all.slice(from + 34)
  if (size > mostBytes) throw damaged('A picture is too large')
  const bytes = all[from + 32] === 0 ? inflated(packed, size) : packed
  if (bytes === undefined || bytes.length === 0) return undefined
  const bounds = new DataView(record.data.buffer, record.data.byteOffset + from + 4, 24)
  return { ending: kind.ending, bytes: kind.ending === 'wmf' ? placeable(bytes, bounds) : bytes }
}
function sizeWhenOpen(entry: OldRecord, store: DataView): number {
  const place = placeOf(entry),
    [data, at] = place === undefined ? [entry.data, 36] : [store, place]
  if (at + 8 > data.byteLength) return 0
  const kind = kinds.get(data.getUint16(at + 2, true)),
    packed = Math.min(data.getUint32(at + 4, true), data.byteLength - at - 8),
    said = at + 8 + (kind?.twice.includes(data.getUint16(at, true) >> 4) === true ? 32 : 16)
  if (kind === undefined) return 0
  return (kind.ending !== 'emf' && kind.ending !== 'wmf') || said + 4 > data.byteLength
    ? packed
    : Math.max(packed, Math.min(data.getUint32(said, true), packed * mostTimes))
}
export class OldPictures {
  readonly #entries: readonly OldRecord[]
  readonly #store: Uint8Array
  readonly #known = new Map<number, OldPicture | undefined>()
  constructor(entries: readonly OldRecord[], store: Uint8Array) {
    this.#entries = entries
    this.#store = store
    const view = new DataView(store.buffer, store.byteOffset, store.byteLength),
      sizes = new Map(
        entries.filter((e) => e.data.byteLength >= 36).map((e, i) => [placeOf(e) ?? -1 - i, sizeWhenOpen(e, view)]),
      )
    let all = 0
    for (const size of sizes.values()) all += size
    if (all > mostInAll)
      throw new NotAnOfficeFile('The pictures are too large to open. Compress them in PowerPoint first')
  }
  at(number: number): OldPicture | undefined {
    const entry = this.#entries[number - 1]
    if (entry === undefined || entry.data.byteLength < 36) return undefined
    const place = placeOf(entry) ?? -number
    if (this.#known.has(place)) return this.#known.get(place)
    const picture = pictureAt(entry, this.#store)
    this.#known.set(place, picture)
    return picture
  }
}

import { Result, Schema } from 'effect'

const end = 0xfffffffe,
  free = 0xffffffff,
  entrySize = 128,
  smallSize = 64,
  largestStream = 64 * 1024 * 1024
export class NotReadable extends Schema.TaggedError<NotReadable, { readonly brand: unique symbol }>()('NotReadable', {
  message: Schema.String,
}) {}
export function notReadable(message: string): never {
  return Result.getOrThrow(Result.fail(new NotReadable({ message })))
}
interface Entry {
  readonly name: string
  readonly kind: number
  readonly left: number
  readonly right: number
  readonly child: number
  readonly start: number
  readonly size: number
}
export class CompoundFile {
  readonly #bytes: Uint8Array
  readonly #view: DataView
  readonly #sector: number
  readonly #next: readonly number[]
  readonly #entries: readonly Entry[]
  #small: { readonly bytes: Uint8Array; readonly next: readonly number[] } | undefined
  constructor(bytes: Uint8Array) {
    this.#bytes = bytes
    this.#view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength)
    if (bytes.length < 512 || this.#long(0) !== 0xe011cfd0 || this.#long(4) !== 0xe11ab1a1)
      notReadable('This is not a compound file')
    const shift = this.#view.getUint16(30, true)
    if (shift !== 9 && shift !== 12) notReadable('This compound file has sectors of an unknown size')
    this.#sector = 1 << shift
    this.#next = this.#table()
    this.#entries = this.#directory()
  }
  #long(at: number): number {
    if (at + 4 > this.#bytes.length) notReadable('This compound file ends too early')
    return this.#view.getUint32(at, true)
  }
  #placeOf(sector: number): number {
    const from = (sector + 1) * this.#sector
    if (from >= this.#bytes.length) notReadable('This compound file points past its end')
    return from
  }
  #table(): readonly number[] {
    const each = this.#sector / 4,
      most = Math.ceil(this.#bytes.length / this.#sector),
      sectors = Array.from({ length: 109 }, (_, i) => this.#long(76 + 4 * i))
    let more = this.#long(68)
    for (let i = 0; more !== end && more !== free && i <= most; i++) {
      const from = this.#placeOf(more)
      for (let j = 0; j < each - 1; j++) sectors.push(this.#long(from + 4 * j))
      more = this.#long(from + this.#sector - 4)
    }
    return sectors
      .filter((s) => s !== free && s !== end)
      .slice(0, most)
      .flatMap((s) => {
        const from = this.#placeOf(s)
        return Array.from({ length: each }, (_, i) =>
          from + 4 * i + 4 > this.#bytes.length ? free : this.#long(from + 4 * i),
        )
      })
  }
  #chain(first: number, size?: number): Uint8Array {
    const parts: Uint8Array[] = []
    let sector = first,
      length = 0
    const seen = new Set<number>()
    while (sector !== end && sector !== free) {
      if (seen.has(sector) || length > largestStream) notReadable('A stream in this compound file is broken')
      seen.add(sector)
      const from = this.#placeOf(sector),
        part = this.#bytes.subarray(from, from + this.#sector)
      parts.push(part)
      length += part.length
      if (size !== undefined && length >= size) break
      sector = this.#next[sector] ?? end
    }
    return joined(parts, size ?? length)
  }
  #directory(): readonly Entry[] {
    const bytes = this.#chain(this.#long(48)),
      view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength)
    return Array.from({ length: Math.floor(bytes.length / entrySize) }, (_, i) => {
      const at = i * entrySize,
        letters = Math.max(0, Math.min(32, view.getUint16(at + 64, true) / 2) - 1)
      return {
        name: Array.from({ length: letters }, (_c, c) => String.fromCharCode(view.getUint16(at + 2 * c, true))).join(
          '',
        ),
        kind: bytes[at + 66] ?? 0,
        left: view.getUint32(at + 68, true),
        right: view.getUint32(at + 72, true),
        child: view.getUint32(at + 76, true),
        start: view.getUint32(at + 116, true),
        size: view.getUint32(at + 120, true),
      }
    })
  }
  #inside(entry: Entry): readonly Entry[] {
    const found: Entry[] = [],
      waiting = [entry.child],
      seen = new Set<number>()
    for (let i = waiting.pop(); i !== undefined; i = waiting.pop()) {
      const one = i === free || seen.has(i) ? undefined : this.#entries[i]
      if (one === undefined) continue
      seen.add(i)
      found.push(one)
      waiting.push(one.left, one.right)
    }
    return found
  }
  #streamOf({ start, size }: Entry): Uint8Array {
    const [root] = this.#entries
    if (size > largestStream) notReadable('A stream in this compound file is too large')
    if (size >= this.#long(56) || root === undefined) return this.#chain(start, size)
    if (this.#small === undefined) {
      const links = this.#chain(this.#long(60)),
        view = new DataView(links.buffer, links.byteOffset, links.byteLength)
      this.#small = {
        bytes: this.#chain(root.start, root.size),
        next: Array.from({ length: Math.floor(links.length / 4) }, (_, i) => view.getUint32(4 * i, true)),
      }
    }
    const { bytes, next } = this.#small,
      parts: Uint8Array[] = []
    for (let at = start, left = size; left > 0; left -= smallSize) {
      if (at === end || at === free || at * smallSize >= bytes.length)
        notReadable('A small stream in this compound file is broken')
      parts.push(bytes.subarray(at * smallSize, (at + 1) * smallSize))
      at = next[at] ?? end
    }
    return joined(parts, size)
  }
  readonly stream = (...path: readonly string[]): Uint8Array | undefined => {
    let at = this.#entries[0]
    for (const name of path) {
      if (at === undefined) return undefined
      at = this.#inside(at).find((e) => e.name.toLowerCase() === name.toLowerCase())
    }
    return at?.kind === 2 ? this.#streamOf(at) : undefined
  }
}
function joined(parts: readonly Uint8Array[], size: number): Uint8Array {
  const all = new Uint8Array(size)
  let at = 0
  for (const part of parts) {
    all.set(part.subarray(0, Math.max(0, size - at)), Math.min(at, size))
    at += part.length
  }
  return all
}

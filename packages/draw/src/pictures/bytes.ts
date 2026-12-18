export class Bytes {
  readonly all: Uint8Array
  readonly #view: DataView
  #at = 0
  #short = false
  constructor(all: Uint8Array) {
    this.all = all
    this.#view = new DataView(all.buffer, all.byteOffset, all.byteLength)
  }
  get at(): number { return this.#at }
  get left(): number { return Math.max(0, this.all.length - this.#at) }
  get short(): boolean { return this.#short }
  readonly to = (at: number): this => { this.#at = Math.max(0, at); return this }
  readonly skip = (count: number): this => this.to(this.#at + count)
  #next(size: number): number | undefined {
    const at = this.#at
    this.#at += size
    if (at + size <= this.all.length) return at
    this.#short = true
    return undefined
  }
  readonly byte = (): number => { const at = this.#next(1); return at === undefined ? 0 : this.#view.getUint8(at) }
  readonly whole16 = (): number => { const at = this.#next(2); return at === undefined ? 0 : this.#view.getUint16(at, true) }
  readonly signed16 = (): number => { const at = this.#next(2); return at === undefined ? 0 : this.#view.getInt16(at, true) }
  readonly whole32 = (): number => { const at = this.#next(4); return at === undefined ? 0 : this.#view.getUint32(at, true) }
  readonly signed32 = (): number => { const at = this.#next(4); return at === undefined ? 0 : this.#view.getInt32(at, true) }
  readonly real = (): number => { const at = this.#next(4), found = at === undefined ? 0 : this.#view.getFloat32(at, true); return Number.isFinite(found) ? found : 0 }
  readonly take = (count: number): Uint8Array => {
    const from = Math.min(this.#at, this.all.length), size = Math.max(0, Math.min(count, this.all.length - from))
    if (size < count) this.#short = true
    this.#at = from + size
    return this.all.subarray(from, from + size)
  }
  readonly part = (from: number, size: number): Uint8Array => {
    const start = Math.min(Math.max(0, from), this.all.length), long = Math.max(0, Math.min(size, this.all.length - start))
    if (long < size) this.#short = true
    return this.all.subarray(start, start + long)
  }
}
const pairOf = (n: number): string => { const level = Math.min(255, Math.max(0, Math.round(n))); return level.toString(16).padStart(2, '0') }
export const hexOf = (red: number, green: number, blue: number): string => `#${pairOf(red)}${pairOf(green)}${pairOf(blue)}`.toUpperCase()
export const colourOf = (value: number): string => hexOf(value & 255, value >> 8 & 255, value >> 16 & 255)
export function wideText(bytes: Uint8Array): string {
  const parts: string[] = []
  for (let i = 0; i + 1 < bytes.length; i += 2) parts.push(String.fromCharCode((bytes[i] ?? 0) | ((bytes[i + 1] ?? 0) << 8)))
  return parts.join('')
}

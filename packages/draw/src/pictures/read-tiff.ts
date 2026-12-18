import { inflated } from '@office/ooxml'
import { blankPixels, fits, turnedPixels, type Pixels } from './pixels.ts'

const mostEntries = 400, mostValues = 200_000
const sizes: ReadonlyMap<number, number> = new Map([[1, 1], [2, 1], [3, 2], [4, 4], [5, 8], [6, 1], [7, 1], [8, 2], [9, 4], [10, 8]])
type Tags = ReadonlyMap<number, readonly number[]>

function readTags(bytes: Uint8Array): Tags {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength), little = bytes[0] === 0x49, out = new Map<number, readonly number[]>()
  const has = (at: number, size: number): boolean => at >= 0 && at + size <= bytes.length, start = has(4, 4) ? view.getUint32(4, little) : 0, count = has(start, 2) ? view.getUint16(start, little) : 0
  for (let i = 0; i < Math.min(count, mostEntries); i++) {
    const at = start + 2 + i * 12
    if (!has(at, 12)) break
    const kind = view.getUint16(at + 2, little), size = sizes.get(kind) ?? 0, many = Math.min(view.getUint32(at + 4, little), mostValues), from = size * many <= 4 ? at + 8 : view.getUint32(at + 8, little)
    if (size === 0 || !has(from, size * many)) continue
    out.set(view.getUint16(at, little), Array.from({ length: many }, (_, n) => { const here = from + n * size; return size === 1 ? view.getUint8(here) : size === 2 ? view.getUint16(here, little) : size === 4 ? view.getUint32(here, little) : view.getUint32(here, little) / Math.max(1, view.getUint32(here + 4, little)) }))
  }
  return out
}
function fromRuns(bytes: Uint8Array, size: number): Uint8Array {
  const out = new Uint8Array(size)
  let to = 0
  for (let at = 0; at < bytes.length && to < size;) {
    const n = bytes[at++] ?? 0
    if (n < 128) { const part = bytes.subarray(at, at + Math.min(n + 1, size - to)); out.set(part, to); to += n + 1; at += n + 1 }
    else if (n > 128) { out.fill(bytes[at++] ?? 0, to, Math.min(size, to + 257 - n)); to += 257 - n }
  }
  return out
}
function fromLzw(bytes: Uint8Array, size: number): Uint8Array {
  const out = new Uint8Array(size), starts = new Uint32Array(4_097), lengths = new Uint16Array(4_097)
  let to = 0, next = 258, width = 9, bits = 0, held = 0, before = -1, beforeLong = 0
  for (const byte of bytes) {
    bits = (bits << 8 | byte) & 0xffffff
    held += 8
    if (held < width) continue
    held -= width
    const code = bits >> held & (1 << width) - 1
    if (code === 257 || to >= size) break
    if (code === 256) { next = 258; width = 9; before = -1; continue }
    const here = to
    if (code < 256) out[to++] = code
    else if (code < next) { const from = starts[code] ?? 0, long = lengths[code] ?? 0; for (let i = 0; i < long && to < size; i++) out[to++] = out[from + i] ?? 0 }
    else if (before >= 0) { for (let i = 0; i < beforeLong && to < size; i++) out[to++] = out[before + i] ?? 0; if (to < size) out[to++] = out[before] ?? 0 }
    else break
    if (before >= 0 && next < 4_096) { starts[next] = before; lengths[next] = beforeLong + 1; next++ }
    before = here
    beforeLong = to - here
    width = next >= 4_095 ? 12 : next >= 2_047 ? 12 : next >= 1_023 ? 11 : next >= 511 ? 10 : 9
  }
  return out
}
function unpacked(bytes: Uint8Array, packing: number, size: number): Uint8Array | undefined {
  switch (packing) {
    case 1: return bytes
    case 5: return fromLzw(bytes, size)
    case 8: case 32_946: return inflated(bytes, size)
    case 32_773: return fromRuns(bytes, size)
    default: return undefined
  }
}
export function tiffSize(bytes: Uint8Array): { readonly across: number; readonly down: number; readonly dotsPerInch: number | undefined; readonly turn: number } {
  const tags = readTags(bytes), one = (tag: number, otherwise: number): number => tags.get(tag)?.[0] ?? otherwise, unit = one(296, 2), dots = one(282, 0)
  return { across: one(256, 0), down: one(257, 0), dotsPerInch: dots === 0 || unit === 1 ? undefined : unit === 3 ? dots * 2.54 : dots, turn: one(274, 1) }
}
export type Tiff = { readonly kind: 'pixels'; readonly pixels: Pixels } | { readonly kind: 'refused'; readonly why: string }
export function readTiff(bytes: Uint8Array): Tiff {
  const tags = readTags(bytes), one = (tag: number, otherwise: number): number => tags.get(tag)?.[0] ?? otherwise, refused = (why: string): Tiff => ({ kind: 'refused', why })
  const width = one(256, 0), height = one(257, 0), packing = one(259, 1), meaning = one(262, 1), samples = one(277, 1), bits = one(258, 1), guess = one(317, 1), apart = one(284, 1) === 2 && samples > 1
  if (!fits(width, height) || !fits(width, height * Math.ceil(samples / 3)) || samples > 8) return refused('A TIFF picture is damaged or too large')
  if (meaning > 5 || meaning === 4 || ![1, 2, 4, 8, 16].includes(bits) || (meaning !== 0 && meaning !== 1 && meaning !== 3 && bits < 8)) return refused('A TIFF picture of a rare kind is not drawn')
  const tiled = tags.has(322), wide = tiled ? one(322, width) : width, high = tiled ? one(323, height) : Math.min(height, one(278, height)), offsets = tags.get(tiled ? 324 : 273) ?? [], counts = tags.get(tiled ? 325 : 279) ?? []
  const each = apart ? 1 : samples, stride = Math.ceil(wide * each * bits / 8), across = Math.ceil(width / Math.max(1, wide)), planes = new Uint8Array(width * height * samples), step = bits === 16 ? 2 : 1, high16 = bytes[0] === 0x49 ? 1 : 0
  if (wide <= 0 || high <= 0 || !fits(wide, high)) return refused('A TIFF picture is damaged or too large')
  const perPlane = across * Math.ceil(height / high)
  for (let i = 0; i < Math.min(offsets.length, perPlane * (apart ? samples : 1)); i++) {
    const from = offsets[i] ?? 0, data = unpacked(bytes.subarray(from, from + (counts[i] ?? bytes.length)), packing, stride * high), plane = apart ? Math.floor(i / perPlane) : 0, place = i % perPlane, left = place % across * wide, top = Math.floor(place / across) * high
    if (data === undefined) return refused('A TIFF picture that is packed in a rare way is not drawn')
    for (let y = 0; y < Math.min(high, height - top); y++) {
      const row = y * stride, shown = Math.min(wide, width - left)
      for (let x = 0; x < shown; x++) for (let s = 0; s < each; s++) {
        const n = x * each + s, to = ((top + y) * width + left + x) * samples + (apart ? plane : s)
        if (bits >= 8) {
          const value = data[row + n * step + (bits === 16 ? high16 : 0)] ?? 0
          planes[to] = guess === 2 && x > 0 ? value + (planes[to - samples] ?? 0) : value
        } else planes[to] = ((data[row + (n * bits >> 3)] ?? 0) >> (8 - bits - n * bits % 8)) & ((1 << bits) - 1)
      }
    }
  }
  const pixels = blankPixels(width, height), { data } = pixels, colours = tags.get(320) ?? [], many = colours.length / 3, most = bits >= 8 ? 255 : (1 << bits) - 1, clear = (tags.get(338)?.[0] ?? 0) > 0, basis = meaning === 2 ? 3 : meaning === 5 ? 4 : 1
  for (let i = 0, from = 0; i < data.length; i += 4, from += samples) {
    const a = planes[from] ?? 0, b = planes[from + 1] ?? 0, c = planes[from + 2] ?? 0, d = planes[from + 3] ?? 0
    data[i + 3] = clear && samples > basis ? planes[from + basis] ?? 255 : 255
    if (meaning === 2) { data[i] = a; data[i + 1] = b; data[i + 2] = c }
    else if (meaning === 5) { data[i] = (255 - a) * (255 - d) / 255; data[i + 1] = (255 - b) * (255 - d) / 255; data[i + 2] = (255 - c) * (255 - d) / 255 }
    else if (meaning === 3) { data[i] = (colours[a] ?? 0) / 257; data[i + 1] = (colours[many + a] ?? 0) / 257; data[i + 2] = (colours[2 * many + a] ?? 0) / 257 }
    else { const level = (meaning === 0 ? most - a : a) / most * 255; data[i] = level; data[i + 1] = level; data[i + 2] = level }
  }
  return { kind: 'pixels', pixels: turnedPixels(pixels, one(274, 1)) }
}

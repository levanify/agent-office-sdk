import { Bytes } from './bytes.ts'
import { blankPixels, fits, type Pixels } from './pixels.ts'

export interface DibPixels { readonly kind: 'pixels'; readonly pixels: Pixels; readonly hasOpacity: boolean; readonly twoColours: boolean }
export type Dib = DibPixels | { readonly kind: 'file'; readonly bytes: Uint8Array; readonly width: number; readonly height: number }
interface Header { readonly width: number; readonly height: number; readonly fromTop: boolean; readonly bits: number; readonly packing: number; readonly colours: readonly number[]; readonly masks: readonly number[]; readonly end: number }
const plain = 0, run8 = 1, run4 = 2, fields = 3, jpeg = 4, png = 5, alphaFields = 6
const grey = (bits: number): readonly number[] => Array.from({ length: 1 << bits }, (_, i) => { const level = Math.round(i / ((1 << bits) - 1) * 255); return level | level << 8 | level << 16 })

function readHeader(bytes: Uint8Array, usesNumbers: boolean): Header | undefined {
  const read = new Bytes(bytes), size = read.whole32()
  if (size === 12) {
    const width = read.whole16(), height = read.whole16(), bits = read.to(10).whole16(), count = bits <= 8 ? 1 << bits : 0
    const colours = Array.from({ length: count }, () => { const b = read.byte(), g = read.byte(), r = read.byte(); return r | g << 8 | b << 16 })
    return { width, height, fromTop: false, bits, packing: plain, colours, masks: [], end: 12 + count * 3 }
  }
  if (size < 40 || size > 4_096 || size > bytes.length) return undefined
  const width = read.signed32(), height = read.signed32(), bits = read.to(14).whole16(), packing = read.whole32(), used = read.to(32).whole32(), ownMasks = size === 40 && (packing === fields || packing === alphaFields) ? packing === fields ? 3 : 4 : 0
  const masks = packing === fields || packing === alphaFields ? Array.from({ length: size >= 56 || packing === alphaFields ? 4 : 3 }, (_, i) => read.to(40 + i * 4).whole32()) : []
  const start = size + ownMasks * 4, count = bits > 8 ? Math.min(used, 256) : bits === 0 ? 0 : Math.min(used === 0 ? 1 << bits : used, 1 << bits)
  read.to(start)
  const colours = usesNumbers ? grey(Math.min(8, Math.max(1, bits))) : Array.from({ length: count }, () => { const b = read.byte(), g = read.byte(), r = read.byte(); read.skip(1); return r | g << 8 | b << 16 })
  return { width: Math.abs(width), height: Math.abs(height), fromTop: height < 0, bits, packing, colours, masks, end: start + count * (usesNumbers ? 2 : 4) }
}
interface Field { readonly by: number; readonly most: number; readonly mask: number }
function fieldOf(mask: number): Field {
  let by = 0
  while (by < 32 && ((mask >>> by) & 1) === 0) by++
  return { by: by % 32, most: mask === 0 ? 0 : mask >>> by, mask }
}
const inField = (value: number, { by, most, mask }: Field): number => (most === 0 ? 0 : ((value & mask) >>> by) / most * 255)
function unpacked(bytes: Uint8Array, width: number, height: number, four: boolean): Uint8Array {
  const out = new Uint8Array(width * height)
  let at = 0, x = 0, y = 0
  const put = (value: number): void => { if (x < width && y < height) out[y * width + x] = value; x++ }
  while (at + 1 < bytes.length && y < height) {
    const count = bytes[at++] ?? 0, value = bytes[at++] ?? 0
    if (count > 0) { for (let i = 0; i < count && x < width; i++) put(four ? (i % 2 === 0 ? value >> 4 : value & 15) : value); continue }
    if (value === 0) { x = 0; y++; continue }
    if (value === 1) break
    if (value === 2) { x += bytes[at++] ?? 0; y += bytes[at++] ?? 0; continue }
    for (let i = 0; i < value; i++) { const one = four ? bytes[at + (i >> 1)] ?? 0 : bytes[at + i] ?? 0; put(four ? (i % 2 === 0 ? one >> 4 : one & 15) : one) }
    const long = four ? (value + 1) >> 1 : value
    at += long + long % 2
  }
  return out
}
function indexed({ width, height, bits, colours, fromTop, packing }: Header, source: Uint8Array, data: Uint8ClampedArray): void {
  const packed = packing === run8 || packing === run4, rows = packed ? unpacked(source, width, height, packing === run4) : source, stride = packed ? width : ((width * bits + 31) >> 5) * 4, size = packed ? 8 : bits, per = 8 / size, most = (1 << size) - 1
  for (let y = 0; y < height; y++) {
    const from = (fromTop ? y : height - 1 - y) * stride
    for (let x = 0, to = y * width * 4; x < width; x++, to += 4) {
      const colour = colours[((rows[from + Math.floor(x / per)] ?? 0) >> (8 - size - (x % per) * size)) & most] ?? 0
      data[to] = colour & 255; data[to + 1] = colour >> 8 & 255; data[to + 2] = colour >> 16 & 255; data[to + 3] = 255
    }
  }
}
function direct({ width, height, bits, fromTop, masks }: Header, source: Uint8Array, data: Uint8ClampedArray): boolean {
  const size = bits / 8, stride = ((width * bits + 31) >> 5) * 4, usual = bits === 16 ? [0x7c00, 0x3e0, 0x1f, 0] : [0xff0000, 0xff00, 0xff, 0xff000000], [red = 0, green = 0, blue = 0, clear = 0] = masks.length >= 3 ? masks : usual
  const r = fieldOf(red), g = fieldOf(green), b = fieldOf(blue), a = fieldOf(bits === 32 && clear === 0 ? ~(red | green | blue) >>> 0 : clear)
  let seen = false
  for (let y = 0; y < height; y++) {
    let from = (fromTop ? y : height - 1 - y) * stride
    for (let x = 0, to = y * width * 4; x < width; x++, to += 4, from += size) {
      const low = (source[from] ?? 0) | (source[from + 1] ?? 0) << 8
      if (size === 3) { data[to] = source[from + 2] ?? 0; data[to + 1] = low >> 8; data[to + 2] = low & 255; data[to + 3] = 255; continue }
      const value = size === 2 ? low : (low | (source[from + 2] ?? 0) << 16 | (source[from + 3] ?? 0) << 24) >>> 0, opacity = a.most === 0 ? 0 : inField(value, a)
      data[to] = inField(value, r); data[to + 1] = inField(value, g); data[to + 2] = inField(value, b); data[to + 3] = opacity
      if (opacity > 0) seen = true
    }
  }
  if (size !== 3 && !seen) for (let i = 3; i < data.length; i += 4) data[i] = 255
  return seen
}
export type Allows = (width: number, height: number) => boolean
export function readDib(info: Uint8Array, allows: Allows, bits?: Uint8Array, usesNumbers = false): Dib | undefined {
  const header = readHeader(info, usesNumbers)
  if (header === undefined) return undefined
  const { width, height, packing } = header, source = bits ?? info.subarray(Math.min(info.length, header.end))
  if (packing === jpeg || packing === png) return { kind: 'file', bytes: source, width, height }
  if (!fits(width, height) || ![1, 4, 8, 16, 24, 32].includes(header.bits) || source.length === 0) return undefined
  const packed = packing === run8 || packing === run4
  if (!packed && ((width * header.bits + 31) >> 5) * 4 * height > source.length * 2 + 64 || !allows(width, height)) return undefined
  const pixels = blankPixels(width, height)
  const hasOpacity = header.bits <= 8 ? (indexed(header, source, pixels.data), false) : direct(header, source, pixels.data)
  return { kind: 'pixels', pixels, hasOpacity, twoColours: header.bits === 1 }
}
export function solid({ data }: Pixels): void { for (let i = 3; i < data.length; i += 4) data[i] = 255 }
export function undoOpacity({ data }: Pixels): void {
  for (let i = 0; i < data.length; i += 4) { const a = data[i + 3] ?? 0; if (a > 0 && a < 255) for (let c = i; c < i + 3; c++) data[c] = (data[c] ?? 0) * 255 / a }
}

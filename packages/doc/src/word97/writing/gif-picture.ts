import { deflated } from '@office/ooxml'

const mostPixels = 16_000_000,
  mostCodes = 4096
interface Frame {
  readonly width: number
  readonly height: number
  readonly pixels: Uint8Array
}
function indexes(bytes: Uint8Array, at: number, count: number): Uint8Array {
  const least = bytes[at] ?? 0,
    out = new Uint8Array(count),
    clear = 1 << least,
    before = new Uint16Array(mostCodes),
    last = new Uint8Array(mostCodes),
    first = new Uint8Array(mostCodes),
    depth = new Uint16Array(mostCodes)
  if (least < 2 || least > 8) return out
  for (let i = 0; i < clear; i++) {
    last[i] = i
    first[i] = i
    depth[i] = 1
  }
  let from = at + 1,
    left = 0,
    held = 0,
    bits = 0,
    size = least + 1,
    next = clear + 2,
    old = -1,
    done = 0
  while (done < count) {
    while (bits < size) {
      if (left === 0) {
        left = bytes[from++] ?? 0
        if (left === 0) return out
      }
      held |= (bytes[from++] ?? 0) << bits
      bits += 8
      left--
    }
    const code = held & ((1 << size) - 1)
    held >>>= size
    bits -= size
    if (code === clear) {
      size = least + 1
      next = clear + 2
      old = -1
      continue
    }
    if (code === clear + 1 || code > next || (old < 0 && code >= clear)) return out
    if (old >= 0 && next < mostCodes) {
      before[next] = old
      first[next] = first[old] ?? 0
      last[next] = code === next ? (first[old] ?? 0) : (first[code] ?? 0)
      depth[next] = (depth[old] ?? 0) + 1
      next++
      if (next === 1 << size && size < 12) size++
    } else if (code >= next) return out
    const length = depth[code] ?? 0
    for (let i = length - 1, one = code; i >= 0; i--) {
      if (done + i < count) out[done + i] = last[one] ?? 0
      one = before[one] ?? 0
    }
    done += length
    old = code
  }
  return out
}
function rowsOf(height: number, isInterlaced: boolean): readonly number[] {
  const all = Array.from({ length: height }, (_, y) => y)
  if (!isInterlaced) return all
  return [
    ...all.filter((y) => y % 8 === 0),
    ...all.filter((y) => y % 8 === 4),
    ...all.filter((y) => y % 4 === 2),
    ...all.filter((y) => y % 2 === 1),
  ]
}
function firstFrame(bytes: Uint8Array): Frame | undefined {
  const byte = (at: number): number => bytes[at] ?? 0,
    word = (at: number): number => byte(at) | (byte(at + 1) << 8),
    width = word(6),
    height = word(8),
    tableSize = (flags: number): number => ((flags & 0x80) === 0 ? 0 : 3 * (2 << (flags & 7)))
  if (byte(0) !== 0x47 || byte(1) !== 0x49 || byte(2) !== 0x46 || width * height === 0 || width * height > mostPixels)
    return undefined
  let at = 13 + tableSize(byte(10)),
    clear = -1
  while (at < bytes.length && byte(at) === 0x21) {
    if (byte(at + 1) === 0xf9 && (byte(at + 3) & 1) !== 0) clear = byte(at + 6)
    at += 2
    while (byte(at) !== 0) at += byte(at) + 1
    at++
  }
  if (byte(at) !== 0x2c) return undefined
  const [x, y, across, down] = [word(at + 1), word(at + 3), word(at + 5), word(at + 7)],
    flags = byte(at + 9),
    own = tableSize(flags),
    colours = own === 0 ? 13 : at + 10,
    pixels = new Uint8Array(width * height * 4)
  if (across * down === 0 || x + across > width || y + down > height) return undefined
  const found = indexes(bytes, at + 10 + own, across * down)
  rowsOf(down, (flags & 0x40) !== 0).forEach((row, i) => {
    for (let column = 0; column < across; column++) {
      const index = found[i * across + column] ?? 0
      if (index === clear) continue
      pixels.set(
        [byte(colours + 3 * index), byte(colours + 3 * index + 1), byte(colours + 3 * index + 2), 255],
        4 * ((y + row) * width + x + column),
      )
    }
  })
  return { width, height, pixels }
}
function chunk(name: string, body: Uint8Array): Uint8Array {
  const out = new Uint8Array(body.length + 12),
    view = new DataView(out.buffer)
  view.setUint32(0, body.length)
  for (let i = 0; i < 4; i++) out[4 + i] = name.charCodeAt(i)
  out.set(body, 8)
  let check = 0xffffffff
  for (let i = 4; i < body.length + 8; i++) {
    check ^= out[i] ?? 0
    for (let bit = 0; bit < 8; bit++) check = (check & 1) === 0 ? check >>> 1 : (check >>> 1) ^ 0xedb88320
  }
  view.setUint32(body.length + 8, check ^ 0xffffffff)
  return out
}
export function pngOfGif(bytes: Uint8Array): Uint8Array | undefined {
  const frame = firstFrame(bytes)
  if (frame === undefined) return undefined
  const { width, height, pixels } = frame,
    head = new Uint8Array(13),
    rows = new Uint8Array(height * (4 * width + 1))
  new DataView(head.buffer).setUint32(0, width)
  new DataView(head.buffer).setUint32(4, height)
  head.set([8, 6], 8)
  for (let y = 0; y < height; y++)
    rows.set(pixels.subarray(4 * y * width, 4 * (y + 1) * width), y * (4 * width + 1) + 1)
  const parts = [
      new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]),
      chunk('IHDR', head),
      chunk('IDAT', deflated(rows)),
      chunk('IEND', new Uint8Array()),
    ],
    out = new Uint8Array(parts.reduce((sum, part) => sum + part.length, 0))
  let at = 0
  for (const part of parts) {
    out.set(part, at)
    at += part.length
  }
  return out
}

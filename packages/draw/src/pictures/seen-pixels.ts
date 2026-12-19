import { deflated, inflated } from '@office/ooxml'

interface Chunk { readonly name: string; readonly body: Uint8Array }
const kept: ReadonlySet<string> = new Set(['IHDR', 'PLTE', 'IDAT', 'IEND', 'tRNS', 'cHRM', 'gAMA', 'iCCP', 'sBIT', 'sRGB', 'cICP', 'bKGD', 'pHYs', 'acTL', 'fcTL', 'fdAT']), mostBytes = 400_000_000
const viewOf = (bytes: Uint8Array): DataView => new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength)
function chunksIn(bytes: Uint8Array): readonly Chunk[] | undefined {
  const view = viewOf(bytes), out: Chunk[] = []
  for (let at = 8; at + 12 <= bytes.length;) {
    const name = String.fromCharCode(...bytes.subarray(at + 4, at + 8)), end = at + 12 + view.getUint32(at)
    if (end > bytes.length) return undefined
    if (kept.has(name)) out.push({ name, body: bytes.subarray(at + 8, end - 4) })
    if (name === 'IEND') return out
    at = end
  }
  return undefined
}
function written(chunks: readonly Chunk[]): Uint8Array {
  const table = Uint32Array.from({ length: 256 }, (_, n) => { let c = n; for (let k = 0; k < 8; k++) c = (c & 1) === 0 ? c >>> 1 : 0xedb88320 ^ (c >>> 1); return c }), out = new Uint8Array(chunks.reduce((sum, c) => sum + 12 + c.body.length, 8)), view = viewOf(out)
  let at = 8
  out.set([137, 80, 78, 71, 13, 10, 26, 10])
  for (const { name, body } of chunks) {
    const end = at + 8 + body.length
    view.setUint32(at, body.length)
    for (let i = 0; i < 4; i++) out[at + 4 + i] = name.charCodeAt(i)
    out.set(body, at + 8)
    let sum = 0xffffffff
    for (let i = at + 4; i < end; i++) sum = (table[(sum ^ (out[i] ?? 0)) & 255] ?? 0) ^ (sum >>> 8)
    view.setUint32(end, (sum ^ 0xffffffff) >>> 0)
    at = end + 4
  }
  return out
}
const unnamed = (profile: Chunk): Chunk => { const at = profile.body.indexOf(0); return { name: profile.name, body: Uint8Array.from([105, 99, 99, ...profile.body.subarray(Math.max(0, at))]) } }

const nearest = (left: number, up: number, corner: number): number => { const p = left + up - corner, a = Math.abs(p - left), b = Math.abs(p - up), c = Math.abs(p - corner); return a <= b && a <= c ? left : b <= c ? up : corner }
function unfiltered(rows: Uint8Array, wide: number, size: number): Uint8Array | undefined {
  const high = rows.length / (wide + 1), out = new Uint8Array(wide * high)
  for (let y = 0; y < high; y++) {
    const kind = rows[y * (wide + 1)] ?? 0, from = y * (wide + 1) + 1, to = y * wide
    if (kind > 4) return undefined
    for (let x = 0; x < wide; x++) {
      const left = x < size ? 0 : out[to + x - size] ?? 0, up = y === 0 ? 0 : out[to + x - wide] ?? 0, corner = x < size || y === 0 ? 0 : out[to + x - wide - size] ?? 0
      out[to + x] = (rows[from + x] ?? 0) + (kind === 0 ? 0 : kind === 1 ? left : kind === 2 ? up : kind === 3 ? (left + up) >> 1 : nearest(left, up, corner))
    }
  }
  return out
}
function cleared(pixels: Uint8Array, size: number, deep: number): boolean {
  let found = false
  for (let at = 0; at < pixels.length; at += size) {
    if (pixels[at + size - 1] !== 0 || (deep === 2 && pixels[at + size - 2] !== 0)) continue
    for (let i = at; i < at + size - deep; i++) if (pixels[i] !== 0) { pixels[i] = 0; found = true }
  }
  return found
}
function filtered(pixels: Uint8Array, wide: number): Uint8Array {
  const high = pixels.length / wide, out = new Uint8Array((wide + 1) * high)
  for (let y = 0; y < high; y++) {
    out[y * (wide + 1)] = 2
    for (let x = 0; x < wide; x++) out[y * (wide + 1) + 1 + x] = (pixels[y * wide + x] ?? 0) - (y === 0 ? 0 : pixels[(y - 1) * wide + x] ?? 0)
  }
  return out
}

export function seenPixels(bytes: Uint8Array): Uint8Array | undefined {
  const chunks = chunksIn(bytes), head = chunks?.[0], names = chunks?.map((c) => c.name) ?? [], see = chunks?.find((c) => c.name === 'tRNS')?.body
  if (chunks === undefined || head?.name !== 'IHDR' || head.body.length < 13 || !names.includes('IDAT')) return undefined
  const view = viewOf(head.body), width = view.getUint32(0), height = view.getUint32(4), depth = head.body[8] ?? 0, colour = head.body[9] ?? 0, moves = names.includes('acTL')
  const same = written(chunks.map((c) => (c.name === 'iCCP' ? unnamed(c) : c)))
  if (moves && !names.slice(0, names.indexOf('IDAT')).includes('fcTL')) return undefined
  if (colour === 3 && see !== undefined && see.filter((a) => a === 0).length > 1) return undefined
  if (colour !== 4 && colour !== 6) return same
  const deep = depth / 8, size = (colour === 4 ? 2 : 4) * deep, wide = width * size, all = (wide + 1) * height
  if (moves || head.body[12] !== 0 || (deep !== 1 && deep !== 2) || !(all > 0) || all > mostBytes) return undefined
  const data = chunks.filter((c) => c.name === 'IDAT').map((c) => c.body), packed = new Uint8Array(data.reduce((sum, d) => sum + d.length, 0))
  let at = 0
  for (const d of data) { packed.set(d, at); at += d.length }
  const rows = inflated(packed, all), pixels = rows?.length === all ? unfiltered(rows, wide, size) : undefined
  if (pixels === undefined) return undefined
  if (!cleared(pixels, size, deep)) return same
  const first = chunks.findIndex((c) => c.name === 'IDAT')
  return written(chunks.flatMap((c, i) => (i === first ? [{ name: 'IDAT', body: deflated(filtered(pixels, wide)) }] : c.name === 'IDAT' ? [] : [c.name === 'iCCP' ? unnamed(c) : c])))
}

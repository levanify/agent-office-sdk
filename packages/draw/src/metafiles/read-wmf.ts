import { Bytes, colourOf } from '../pictures/bytes.ts'
import { readDib } from '../pictures/read-dib.ts'
import { boxPath } from './affine.ts'
import { stretched } from './dib-in-record.ts'
import { hatchBrush, penOf, type GdiObject, type Region } from './gdi-objects.ts'
import type { Gdi } from './gdi.ts'
import { ObjectShelf } from './object-shelf.ts'

type Box = readonly [number, number, number, number]
export interface WmfHead { readonly start: number; readonly left: number; readonly top: number; readonly wide: number; readonly high: number; readonly inch: number; readonly known: boolean; readonly inner: Uint8Array | undefined }
const placeable = 0x9ac6cdd7, mostParts = 60_000, innerSign = 0x43464d57, mostInner = 200_000_000
const windowFrom = 0x20b, windowSize = 0x20c, escape = 0x626, text = 0x521

function* recordsIn(bytes: Uint8Array, start: number): Generator<{ readonly what: number; readonly r: Bytes; readonly size: number; readonly whole: boolean }> {
  let at = start
  while (at + 6 <= bytes.length) {
    const head = new Bytes(bytes).to(at), size = head.whole32() * 2, what = head.whole16()
    if (what === 0) return
    const whole = size >= 6 && at + size <= bytes.length
    if (size < 6) { yield { what: -1, r: head, size, whole: false }; return }
    yield { what, r: new Bytes(bytes.subarray(at, Math.min(bytes.length, at + size))).to(6), size, whole }
    if (!whole) return
    at += size
  }
}
export function isWmf(bytes: Uint8Array): boolean {
  const r = new Bytes(bytes), type = r.whole32() === placeable ? 1 : r.to(0).whole16()
  return bytes.length >= 18 && (type === 1 || type === 2)
}
export function wmfHead(bytes: Uint8Array): WmfHead {
  const r = new Bytes(bytes), placed = r.whole32() === placeable, left = placed ? r.to(6).signed16() : 0, top = placed ? r.signed16() : 0, right = placed ? r.signed16() : 0, bottom = placed ? r.signed16() : 0, inch = placed ? Math.max(1, r.whole16()) : 96, before = !placed ? 0 : r.to(22).whole16() === 0 && r.whole16() === 1 ? 24 : 22, start = before + Math.max(18, new Bytes(bytes).to(before + 2).whole16() * 2)
  let from: readonly [number, number] = [0, 0], size: readonly [number, number] | undefined, had = 0
  const parts: Uint8Array[] = []
  for (const { what, r: one } of recordsIn(bytes, start)) {
    if (what === windowFrom && size === undefined) { const y = one.signed16(); from = [one.signed16(), y] }
    if (what === windowSize && size === undefined) { const y = one.signed16(), x = one.signed16(); if (x !== 0 && y !== 0) size = [x, y] }
    if (what === escape && one.whole16() === 15 && one.to(10).whole32() === innerSign) { const part = one.to(32).whole32(); one.to(44); const data = one.take(part); had += data.length; if (had < mostInner) parts.push(data) }
  }
  const inner = parts.length === 0 ? undefined : joined(parts), usable = inner !== undefined && new Bytes(inner).to(40).whole32() === 0x464d4520 && new Bytes(inner).to(48).whole32() <= inner.length ? inner : undefined
  if (placed && right !== left && bottom !== top) return { start, left, top, wide: right - left, high: bottom - top, inch, known: true, inner: usable }
  return { start, left: from[0], top: from[1], wide: size?.[0] ?? 1_000, high: size?.[1] ?? 1_000, inch: Math.max(96, Math.max(Math.abs(size?.[0] ?? 0), Math.abs(size?.[1] ?? 0)) / 10), known: size !== undefined, inner: usable }
}
function joined(parts: readonly Uint8Array[]): Uint8Array {
  const out = new Uint8Array(parts.reduce((sum, p) => sum + p.length, 0))
  let at = 0
  for (const part of parts) { out.set(part, at); at += part.length }
  return out
}
export function playWmf(gdi: Gdi, bytes: Uint8Array, start: number): void {
  const objects = new ObjectShelf()
  for (const { what, r, size, whole } of recordsIn(bytes, start)) {
    if (gdi.out.full) return
    if (!whole) gdi.out.note('A damaged metafile is drawn up to where it breaks')
    if (what >= 0) record(gdi, objects, what, size, r)
  }
}
function regionOf(r: Bytes): Region {
  const boxes: Box[] = [], scans = r.skip(10).whole16()
  r.skip(10)
  for (let i = 0; i < scans && r.left > 8 && boxes.length < mostParts; i++) {
    const count = r.whole16(), top = r.signed16(), bottom = r.signed16()
    for (let n = 0; n + 1 < count && r.left >= 4; n += 2) { const left = r.signed16(); boxes.push([left, top, r.signed16(), bottom]) }
    r.skip(2)
  }
  return { kind: 'region', boxes }
}
function made(gdi: Gdi, what: number, r: Bytes): GdiObject {
  switch (what) {
    case 0x2fa: { const style = r.whole16(), width = Math.abs(r.signed16()); r.skip(2); return penOf(style | 0x10000 * (width > 1 ? 1 : 0), width, colourOf(r.whole32())) }
    case 0x2fc: { const style = r.whole16(), colour = colourOf(r.whole32()), hatch = r.whole16(); return style === 1 ? { kind: 'brush', look: 'none' } : style === 2 ? hatchBrush(hatch, colour) : { kind: 'brush', look: 'solid', colour } }
    case 0x2fb: {
      const height = r.signed16(), width = r.signed16(), angle = r.signed16(), weight = r.skip(2).signed16(), italic = r.byte() !== 0, underline = r.byte() !== 0, strike = r.byte() !== 0, charset = r.byte()
      return { kind: 'font', height, width, angle, bold: weight >= 600, italic, underline, strike, charset, family: gdi.words.nameOf(r.skip(4).take(Math.min(32, r.left)), charset) }
    }
    case 0x142: {
      const usage = r.skip(2).whole16(), dib = readDib(r.take(r.left), gdi.out.allows, undefined, usage === 1)
      if (dib?.kind === 'pixels') return { kind: 'brush', look: 'tiles', pixels: dib.pixels, twoColours: dib.twoColours }
      break
    }
    case 0x6ff: return regionOf(r)
    case 0xf7: return { kind: 'colours' }
  }
  gdi.out.note('A fill of small pictures in a metafile cannot be read')
  return { kind: 'brush', look: 'solid', colour: '#C0C0C0' }
}
function drawPicture(gdi: Gdi, what: number, size: number, r: Bytes): void {
  const bare = size / 2 === (what >> 8) + 3, two = (): readonly [number, number] => { const y = r.signed16(); return [r.signed16(), y] }
  if (what === 0xd33) {
    const usage = r.whole16(), from = (r.skip(4), two()), [wide, high] = two(), to = two()
    stretched(gdi, readDib(r.take(r.left), gdi.out.allows, undefined, usage === 1), [from[0], 0, wide, high], [to[0], to[1], wide, high], 0xcc)
    return
  }
  const rule = r.whole32() >>> 16 & 255, usage = what === 0xf43 ? r.whole16() : 0, stretches = what !== 0x940 && what !== 0x922, taken = stretches ? two() : undefined, from = two()
  if (bare) r.skip(2)
  const room = two(), to = two(), wide = taken ?? room
  if (what === 0x922 || what === 0xb23) { if (!bare) { gdi.out.note('A picture of a very old kind in a metafile is not drawn'); return } }
  if (bare) { gdi.fillBox([to[0], to[1], to[0] + room[0], to[1] + room[1]], rule); return }
  const dib = readDib(r.take(r.left), gdi.out.allows, undefined, usage === 1), height = dib === undefined ? 0 : dib.kind === 'pixels' ? dib.pixels.height : dib.height
  stretched(gdi, dib, [from[0], what === 0xf43 ? height - from[1] - wide[1] : from[1], ...wide], [...to, ...room], rule)
}
function drawText(gdi: Gdi, what: number, r: Bytes): void {
  const { words, look: { font } } = gdi
  if (what === text) {
    const count = r.whole16(), data = r.take(count), y = r.skip(count % 2).signed16(), x = r.signed16()
    gdi.text({ text: words.textOf(data, font.charset, undefined).text, x, y })
    return
  }
  const y = r.signed16(), x = r.signed16(), count = r.whole16(), options = r.whole16(), box: Box | undefined = (options & 6) === 0 ? undefined : [r.signed16(), r.signed16(), r.signed16(), r.signed16()], data = r.take(count)
  r.skip(count % 2)
  const given = r.left >= count * 2 && count > 0 ? Array.from({ length: count }, () => r.signed16()) : undefined, read = words.textOf(data, font.charset, given)
  gdi.text({ text: read.text, steps: read.steps, x, y, box, behind: (options & 2) !== 0, cut: (options & 4) !== 0 })
}
function record(gdi: Gdi, objects: ObjectShelf, what: number, size: number, r: Bytes): void {
  const { look } = gdi, two = (): readonly [number, number] => { const y = r.signed16(); return [r.signed16(), y] }, box = (): Box => { const [right, bottom] = two(), [left, top] = two(); return [left, top, right, bottom] }
  const points = (count: number): readonly number[] => Array.from({ length: Math.min(count * 2, Math.floor(r.left / 2)) }, () => r.signed16()), times = (n: number, by: number, from: number): number => (from === 0 ? n : n * by / from)
  switch (what) {
    case 0x1e: gdi.save(); return
    case 0x127: gdi.restore(r.signed16()); return
    case 0x102: gdi.set({ opaque: r.whole16() === 2 }); return
    case 0x104: gdi.set({ rule: r.whole16() }); return
    case 0x106: gdi.set({ evenOdd: r.whole16() === 1 }); return
    case 0x12e: gdi.set({ align: r.whole16() }); return
    case 0x201: gdi.set({ paper: colourOf(r.whole32()) }); return
    case 0x209: gdi.set({ ink: colourOf(r.whole32()) }); return
    case windowFrom: gdi.set({ from: two() }); return
    case 0x20f: { const [x, y] = two(); gdi.set({ from: [look.from[0] + x, look.from[1] + y] }); return }
    case windowSize: { const now = two(); if (now[0] !== 0 && now[1] !== 0) gdi.set({ size: now }); return }
    case 0x410: { const [yd, yn, xd, xn] = [r.signed16(), r.signed16(), r.signed16(), r.signed16()]; gdi.set({ size: [times(look.size[0], xn, xd), times(look.size[1], yn, yd)] }); return }
    case 0x213: gdi.lineTo(...two()); return
    case 0x214: gdi.moveTo(...two()); return
    case 0x220: gdi.moveClip(...two()); return
    case 0x415: gdi.clipBox(box(), 'without'); return
    case 0x416: gdi.clipBox(box(), 'both'); return
    case 0x418: gdi.ellipse(box()); return
    case 0x41b: gdi.box(box()); return
    case 0x61c: { const round = two(); gdi.roundBox(box(), ...round); return }
    case 0x817: case 0x81a: case 0x830: { const end = two(), start = two(); gdi.arc(box(), start, end, what === 0x817 ? 'arc' : what === 0x81a ? 'pie' : 'chord'); return }
    case 0x324: gdi.polygons([points(r.whole16())]); return
    case 0x325: gdi.lines(points(r.whole16())); return
    case 0x538: { const counts = Array.from({ length: Math.min(r.whole16(), mostParts, Math.floor(r.left / 2)) }, () => r.whole16()); gdi.polygons(counts.map(points).filter((p) => p.length >= 4)); return }
    case 0x41f: { const colour = colourOf(r.whole32()), [x, y] = two(); gdi.emit([{ kind: 'path', path: boxPath(gdi.matrix, x, y, x + 1, y + 1), fill: { kind: 'solid', colour } }]); return }
    case 0x61d: { const rule = r.whole32() >>> 16 & 255, [width, height] = two(), [x, y] = two(); gdi.fillBox([x, y, x + width, y + height], rule); return }
    case 0x922: case 0x940: case 0xb23: case 0xb41: case 0xd33: case 0xf43: drawPicture(gdi, what, size, r); return
    case text: case 0xa32: drawText(gdi, what, r); return
    case 0x2fa: case 0x2fb: case 0x2fc: case 0x142: case 0x1f9: case 0x6ff: case 0xf7: objects.putInFirstGap(made(gdi, what, r)); return
    case 0x12d: gdi.select(objects.get(r.whole16())); return
    case 0x12c: { const found = objects.get(r.whole16()); gdi.clipRegion(found?.kind === 'region' ? found : undefined, 'instead'); return }
    case 0x1f0: objects.drop(r.whole16()); return
    case 0x228: case 0x12b: { const region = objects.get(r.whole16()), brush = what === 0x12b ? look.brush : objects.get(r.whole16()); if (region?.kind === 'region' && brush?.kind === 'brush') gdi.fillRegion(region, brush); return }
    case 0x108: case 0x20a: if (r.whole16() !== 0) gdi.out.note('Words in a metafile that are spread out are drawn closer together'); return
    case 0x419: case 0x548: case 0x12a: case 0x429: gdi.out.note('A part of a metafile of a rare kind is not drawn'); return
    case 0x103: { const mode = r.whole16(); if (mode > 1 && mode < 7) gdi.out.note('A metafile that says its own measure can be drawn at another size'); return }
    case 0x149: if (r.whole16() === 1) gdi.out.note('A metafile that is laid out from right to left is drawn from left to right')
  }
}

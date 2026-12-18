import type { Matrix } from '../model/drawing.ts'
import { Bytes, hexOf, wideText } from '../pictures/bytes.ts'
import { pixelSize } from '../pictures/natural-size.ts'
import { blankPixels, fits } from '../pictures/pixels.ts'
import { undoOpacity, type Dib } from '../pictures/read-dib.ts'
import { plusHatches } from './plus-hatches.data.ts'

export interface PlusInk { readonly colour: string; readonly opacity: number }
export interface PlusStop extends PlusInk { readonly at: number }
export type PlusBrush =
  | ({ readonly kind: 'brush'; readonly look: 'solid' } & PlusInk)
  | { readonly kind: 'brush'; readonly look: 'hatch'; readonly name: string; readonly fore: PlusInk; readonly back: PlusInk }
  | { readonly kind: 'brush'; readonly look: 'line'; readonly box: readonly [number, number, number, number]; readonly stops: readonly PlusStop[]; readonly matrix: Matrix }
  | { readonly kind: 'brush'; readonly look: 'round'; readonly centre: readonly [number, number]; readonly edge: readonly number[]; readonly stops: readonly PlusStop[]; readonly matrix: Matrix }
  | { readonly kind: 'brush'; readonly look: 'tiles'; readonly image: PlusImage; readonly matrix: Matrix }
export interface PlusPen { readonly kind: 'pen'; readonly width: number; readonly unit: number; readonly brush: PlusBrush; readonly cap: 'butt' | 'round' | 'square'; readonly join: 'miter' | 'round' | 'bevel'; readonly dash: readonly number[]; readonly marked: boolean }
export interface PlusPath { readonly kind: 'path'; readonly points: readonly number[]; readonly types: readonly number[] }
export type PlusRegionPart = { readonly how: 'box'; readonly box: readonly [number, number, number, number] } | { readonly how: 'path'; readonly path: PlusPath } | { readonly how: 'nothing' } | { readonly how: 'all' } | { readonly how: 'joined'; readonly by: number; readonly first: PlusRegionPart; readonly second: PlusRegionPart }
export interface PlusRegion { readonly kind: 'region'; readonly part: PlusRegionPart }
export type PlusImage = { readonly kind: 'image'; readonly look: 'picture'; readonly dib: Dib; readonly width: number; readonly height: number } | { readonly kind: 'image'; readonly look: 'metafile'; readonly bytes: Uint8Array } | { readonly kind: 'image'; readonly look: 'broken' }
export interface PlusFont { readonly kind: 'font'; readonly family: string; readonly size: number; readonly unit: number; readonly bold: boolean; readonly italic: boolean; readonly underline: boolean; readonly strike: boolean }
export interface PlusFormat { readonly kind: 'format'; readonly across: number; readonly down: number; readonly wraps: boolean; readonly upright: boolean }
export type PlusObject = PlusBrush | PlusPen | PlusPath | PlusRegion | PlusImage | PlusFont | PlusFormat

const mostPoints = 1_000_000, same: Matrix = [1, 0, 0, 1, 0, 0] as const
const flag = (flags: number, bit: number): boolean => (flags & bit) !== 0
export function inkOf(argb: number): PlusInk { return { colour: hexOf(argb >> 16 & 255, argb >> 8 & 255, argb & 255), opacity: (argb >>> 24) / 255 } }
export const matrixIn = (r: Bytes): Matrix => [r.real(), r.real(), r.real(), r.real(), r.real(), r.real()]
const realBox = (r: Bytes): readonly [number, number, number, number] => [r.real(), r.real(), r.real(), r.real()]
function shortStep(r: Bytes): number {
  const first = r.byte()
  if ((first & 0x80) === 0) return first >= 0x40 ? first - 0x80 : first
  const whole = (first & 0x7f) << 8 | r.byte()
  return whole >= 0x4000 ? whole - 0x8000 : whole
}
export function plusPoints(r: Bytes, count: number, flags: number): readonly number[] {
  const steps = flag(flags, 0x800), small = flag(flags, 0x4000), many = Math.min(count, mostPoints, Math.floor(r.left / (steps ? 2 : small ? 4 : 8))), out: number[] = []
  let x = 0, y = 0
  for (let i = 0; i < many; i++) {
    if (steps) { x += shortStep(r); y += shortStep(r); out.push(x, y) } else if (small) out.push(r.signed16(), r.signed16()); else out.push(r.real(), r.real())
  }
  return out
}
function readPath(r: Bytes): PlusPath {
  const count = r.skip(4).whole32(), flags = r.whole32(), points = plusPoints(r, count, flags), many = points.length / 2, types: number[] = []
  if (flag(flags, 0x1000)) while (types.length < many && r.left >= 2) { const run = r.byte() & 0x3f, type = r.byte(); for (let i = 0; i < Math.max(1, run) && types.length < many; i++) types.push(type) }
  else for (let i = 0; i < many; i++) types.push(r.byte())
  return { kind: 'path', points, types }
}
function blended(first: PlusInk, last: PlusInk, r: Bytes, flags: number): readonly PlusStop[] {
  const count = flag(flags, 4) || flag(flags, 8) || flag(flags, 16) ? Math.min(r.whole32(), 1_000) : 0, at = Array.from({ length: count }, () => r.real())
  if (count === 0) return [{ at: 0, ...first }, { at: 1, ...last }]
  if (flag(flags, 4)) return at.map((n) => ({ at: n, ...inkOf(r.whole32()) }))
  const part = (colour: string, i: number): number => Number.parseInt(colour.slice(i, i + 2), 16)
  return at.map((n) => { const share = r.real(), mix = (a: number, b: number): number => a + (b - a) * share, level = (i: number): number => mix(part(first.colour, i), part(last.colour, i)); return { at: n, opacity: mix(first.opacity, last.opacity), colour: hexOf(level(1), level(3), level(5)) } })
}
function averageInk(colours: readonly number[]): PlusInk {
  const part = (by: number): number => colours.reduce((sum, c) => sum + (c >>> by & 255), 0) / Math.max(1, colours.length)
  return { colour: hexOf(part(16), part(8), part(0)), opacity: part(24) / 255 }
}
function readBrush(r: Bytes): PlusBrush {
  const type = r.skip(4).whole32()
  if (type === 1) { const style = r.whole32(); return { kind: 'brush', look: 'hatch', name: plusHatches[style] ?? 'pct50', fore: inkOf(r.whole32()), back: inkOf(r.whole32()) } }
  if (type === 2) { const flags = r.whole32(); r.skip(4); const matrix = flag(flags, 2) ? matrixIn(r) : same; return { kind: 'brush', look: 'tiles', matrix, image: readImage(r) } }
  if (type === 4) {
    const flags = r.whole32(), box = realBox(r.skip(4)), first = inkOf(r.whole32()), last = inkOf(r.whole32()), matrix = flag(flags, 2) ? matrixIn(r.skip(8)) : (r.skip(8), same)
    return { kind: 'brush', look: 'line', box, matrix, stops: blended(first, last, r, flags) }
  }
  if (type === 3) {
    const flags = r.whole32(), middle = inkOf(r.skip(4).whole32()), centre = [r.real(), r.real()] as const, count = Math.min(r.whole32(), 10_000), around = Array.from({ length: count }, () => r.whole32()), size = r.whole32(), next = r.at, edge = flag(flags, 1) ? readPath(new Bytes(r.part(next, size))).points : plusPoints(r, size, 0)
    if (flag(flags, 1)) r.to(next + size)
    const matrix = flag(flags, 2) ? matrixIn(r) : same, outer = averageInk(around), stops = blended(outer, middle, r, flags)
    return { kind: 'brush', look: 'round', centre, edge, matrix, stops: stops.map((s) => ({ ...s, at: 1 - s.at })).reverse() }
  }
  return { kind: 'brush', look: 'solid', ...inkOf(r.whole32()) }
}
const dashes: readonly (readonly number[])[] = [[], [3, 1], [1, 1], [3, 1, 1, 1], [3, 1, 1, 1, 1, 1]], joins = ['miter', 'bevel', 'round', 'miter'] as const
function readPen(r: Bytes): PlusPen {
  const flags = r.skip(8).whole32(), unit = r.whole32(), width = r.real()
  if (flag(flags, 1)) r.skip(24)
  const start = flag(flags, 2) ? r.whole32() : 0, end = flag(flags, 4) ? r.whole32() : 0, join = flag(flags, 8) ? r.whole32() : 0
  if (flag(flags, 0x10)) r.skip(4)
  const style = flag(flags, 0x20) ? r.whole32() : 0
  if (flag(flags, 0x40)) r.skip(4)
  if (flag(flags, 0x80)) r.skip(4)
  const own = flag(flags, 0x100) ? Array.from({ length: Math.min(r.whole32(), 64) }, () => r.real()) : undefined
  if (flag(flags, 0x200)) r.skip(4)
  if (flag(flags, 0x400)) r.skip(Math.min(r.whole32(), 64) * 4)
  for (const bit of [0x800, 0x1000]) if (flag(flags, bit)) r.skip(r.whole32())
  return { kind: 'pen', width, unit, cap: start === 2 ? 'round' : start === 1 ? 'square' : 'butt', join: joins[join] ?? 'miter', dash: own ?? dashes[style] ?? [], marked: start > 0x10 || end > 0x10 || flag(flags, 0x1800), brush: readBrush(r) }
}
function readRegionPart(r: Bytes, depth: number): PlusRegionPart {
  const type = r.whole32()
  if (type === 0x10000000) return { how: 'box', box: realBox(r) }
  if (type === 0x10000001) { const size = r.whole32(), next = r.at + size, path = readPath(new Bytes(r.part(r.at, size))); r.to(next); return { how: 'path', path } }
  if (type === 0x10000002 || depth > 200) return { how: 'nothing' }
  if (type < 1 || type > 5) return { how: 'all' }
  const first = readRegionPart(r, depth + 1)
  return { how: 'joined', by: type, first, second: readRegionPart(r, depth + 1) }
}
export function readImage(r: Bytes): PlusImage {
  const type = r.skip(4).whole32(), broken: PlusImage = { kind: 'image', look: 'broken' }
  if (type === 2) { const size = r.skip(4).whole32(); return { kind: 'image', look: 'metafile', bytes: r.take(Math.min(size, r.left)) } }
  if (type !== 1) return broken
  const width = r.signed32(), height = r.signed32(), stride = r.signed32(), format = r.whole32(), packed = r.whole32() === 1
  if (packed) { const bytes = r.take(r.left), size = pixelSize(bytes); return size === undefined ? broken : { kind: 'image', look: 'picture', ...size, dib: { kind: 'file', bytes, ...size } } }
  const bits = format >> 8 & 255, indexed = flag(format, 0x10000), wide = Math.abs(stride)
  if (!fits(width, height) || wide < width * bits / 8 - 1 || ![1, 4, 8, 16, 24, 32, 48, 64].includes(bits)) return broken
  const colours = indexed ? Array.from({ length: Math.min(r.skip(4).whole32(), 256) }, () => r.whole32()) : [], data = r.take(Math.min(r.left, wide * height)), pixels = data.length * 2 < wide * height ? blankPixels(1, 1) : blankPixels(width, height), out = pixels.data, clear = flag(format, 0x40000)
  if (pixels.width !== width) return broken
  for (let y = 0; y < height; y++) for (let x = 0, to = y * width * 4; x < width; x++, to += 4) {
    const at = y * wide + (x * bits >> 3), low = (data[at] ?? 0) | (data[at + 1] ?? 0) << 8
    let argb = 0
    if (indexed) argb = colours[((data[at] ?? 0) >> (8 - bits - x * bits % 8)) & ((1 << bits) - 1)] ?? 0
    else if (bits === 16) { const green = (format & 255) === 6, r5 = green ? low >> 11 : low >> 10 & 31, g5 = green ? (low >> 5 & 63) / 63 : (low >> 5 & 31) / 31; argb = (Math.round(r5 / 31 * 255) << 16 | Math.round(g5 * 255) << 8 | Math.round((low & 31) / 31 * 255) | ((format & 255) === 7 && low < 0x8000 ? 0 : 0xff000000)) >>> 0 }
    else if (bits >= 48) { const level = (n: number): number => Math.min(255, Math.round(((data[at + n * 2] ?? 0) | (data[at + n * 2 + 1] ?? 0) << 8) / 8192 * 255)); argb = ((bits === 64 ? level(3) : 255) << 24 | level(2) << 16 | level(1) << 8 | level(0)) >>> 0 }
    else argb = (low | (data[at + 2] ?? 0) << 16 | (bits === 32 && clear ? data[at + 3] ?? 0 : 255) << 24) >>> 0
    out[to] = argb >> 16 & 255; out[to + 1] = argb >> 8 & 255; out[to + 2] = argb & 255; out[to + 3] = argb >>> 24
  }
  if (flag(format, 0x80000)) undoOpacity(pixels)
  return { kind: 'image', look: 'picture', width, height, dib: { kind: 'pixels', pixels, hasOpacity: false, twoColours: false } }
}
export function plusObject(type: number, data: Uint8Array): PlusObject | undefined {
  const r = new Bytes(data)
  switch (type) {
    case 1: return readBrush(r)
    case 2: return readPen(r)
    case 3: return readPath(r)
    case 4: return { kind: 'region', part: readRegionPart(r.skip(8), 0) }
    case 5: return readImage(r)
    case 6: { const size = r.skip(4).real(), unit = r.whole32(), style = r.whole32(), long = r.skip(4).whole32(); return { kind: 'font', size, unit, bold: flag(style, 1), italic: flag(style, 2), underline: flag(style, 4), strike: flag(style, 8), family: wideText(r.take(Math.min(long, 256) * 2)) } }
    case 7: { const flags = r.skip(4).whole32(), across = r.skip(4).whole32(); return { kind: 'format', across, down: r.whole32(), wraps: !flag(flags, 0x1000), upright: flag(flags, 2) } }
    default: return undefined
  }
}

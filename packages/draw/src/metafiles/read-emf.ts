import type { Matrix } from '../model/drawing.ts'
import { Bytes, colourOf, wideText } from '../pictures/bytes.ts'
import { then } from './affine.ts'
import type { Joining } from './collected.ts'
import { meshMarks } from './colour-mesh.ts'
import { dibAt } from './dib-in-record.ts'
import { drawEmfPicture, pictureRecords } from './emf-pictures.ts'
import { hatchBrush, penOf, stockObject, type Brush, type FontLook, type GdiObject, type Region } from './gdi-objects.ts'
import type { Gdi, Painted } from './gdi.ts'

type Box = readonly [number, number, number, number]
export interface PlusRecords { readonly play: (bytes: Uint8Array) => void; readonly lendsGdi: boolean }
export const plusSign = 0x2b464d45
const joinings: ReadonlyMap<number, Joining> = new Map([[1, 'both'], [2, 'either'], [3, 'only_one'], [4, 'without'], [5, 'instead']])
const mostObjects = 20_000, mostParts = 100_000, scaled = (n: number, by: number, from: number): number => (from === 0 ? n : n * by / from)
const byteOptions = { glyphs: 0x10, behind: 2, cut: 4, pairs: 0x2000, noBox: 0x100, narrow: 0x200 } as const

export function logFont(r: Bytes): Omit<FontLook, 'family' | 'kind'> {
  const height = r.signed32(), width = r.signed32(), angle = r.signed32(), weight = r.skip(4).signed32(), italic = r.byte() !== 0, underline = r.byte() !== 0, strike = r.byte() !== 0, charset = r.byte()
  r.skip(4)
  return { height, width, angle, bold: weight >= 600, italic, underline, strike, charset }
}
export const untilZero = (text: string): string => { const end = text.indexOf('\0'); return end < 0 ? text : text.slice(0, end) }
function regionOf(r: Bytes, size: number): Region | undefined {
  if (size < 32) return undefined
  const count = Math.min(r.skip(8).whole32(), mostParts, Math.floor((size - 32) / 16))
  r.skip(20)
  return { kind: 'region', boxes: Array.from({ length: count }, () => [r.signed32(), r.signed32(), r.signed32(), r.signed32()] as const) }
}

export function playEmf(gdi: Gdi, bytes: Uint8Array, plus?: PlusRecords): void {
  const objects = new Map<number, GdiObject>()
  let at = 0, ended = false
  while (at + 8 <= bytes.length && !ended && !gdi.out.full) {
    const head = new Bytes(bytes).to(at), type = head.whole32(), size = head.whole32()
    if (size < 8 || at + size > bytes.length) { gdi.out.note('A damaged metafile is drawn up to where it breaks'); break }
    ended = type === 14
    const r = new Bytes(bytes.subarray(at, at + size)).to(8)
    if (type === 70) { if (plus !== undefined && r.to(12).whole32() === plusSign) { plus.play(r.all.subarray(16, 12 + new Bytes(r.all).to(8).whole32())); gdi.quieten(!plus.lendsGdi) } }
    else record(gdi, objects, type, size, r)
    at += size
  }
}
function pointsIn(r: Bytes, count: number, small: boolean): readonly number[] {
  const many = Math.min(count, Math.floor(r.left / (small ? 4 : 8))), out: number[] = []
  for (let i = 0; i < many * 2; i++) out.push(small ? r.signed16() : r.signed32())
  return out
}
function drawPoints(gdi: Gdi, type: number, r: Bytes): void {
  const small = type >= 85, kind = small ? type - 83 : type
  r.to(24)
  if (kind === 7 || kind === 8) {
    const parts = Math.min(r.whole32(), mostParts, Math.floor(r.left / 4)), total = r.whole32(), counts = Array.from({ length: parts }, () => r.whole32()), lists: (readonly number[])[] = []
    let left = total
    for (const count of counts) { const points = pointsIn(r, Math.min(count, left), small); left -= points.length / 2; if (points.length >= 4) lists.push(points) }
    if (kind === 8) gdi.polygons(lists); else for (const points of lists) gdi.lines(points)
    return
  }
  const count = r.whole32(), points = pointsIn(r, count, small)
  if (points.length < 2) return
  if (kind === 2) gdi.curves(points)
  else if (kind === 3) gdi.polygons([points])
  else if (kind === 4) gdi.lines(points)
  else if (kind === 5) gdi.curvesTo(points)
  else gdi.linesTo(points)
}
function drawText(gdi: Gdi, type: number, r: Bytes): void {
  const { look: { font }, words } = gdi
  const said = (data: Uint8Array, options: number, wide: boolean): string | undefined => {
    if ((options & byteOptions.glyphs) !== 0) return words.fromGlyphs(Array.from(wideText(data), (c) => c.charCodeAt(0)), font.family)
    return wide ? wideText(data) : undefined
  }
  if (type === 108) {
    const x = r.signed32(), y = r.signed32(), count = r.whole32(), options = r.whole32(), box: Box | undefined = (options & byteOptions.noBox) !== 0 ? (r.skip(12), undefined) : [r.skip(12).signed32(), r.signed32(), r.signed32(), r.signed32()], narrow = (options & byteOptions.narrow) !== 0, data = r.take(Math.min(count, 32_000) * (narrow ? 1 : 2))
    const text = narrow ? Array.from(data, (c) => String.fromCharCode(c)).join('') : said(data, options, true)
    if (text !== undefined) gdi.text({ text, x, y, box, behind: (options & byteOptions.behind) !== 0, cut: (options & byteOptions.cut) !== 0 })
    return
  }
  const mode = r.to(24).whole32(), many = type >= 96 ? Math.min(r.skip(8).whole32(), mostParts) : (r.skip(8), 1)
  gdi.set({ turns: mode === 2 })
  for (let i = 0; i < many && r.left >= 40; i++) {
    const x = r.signed32(), y = r.signed32(), count = Math.min(r.whole32(), 32_000), from = r.whole32(), options = r.whole32(), box: Box = [r.signed32(), r.signed32(), r.signed32(), r.signed32()], spacing = r.whole32(), next = r.at, wide = type === 84 || type === 97
    const data = r.part(from, count * (wide ? 2 : 1)), each = (options & byteOptions.pairs) !== 0 ? 2 : 1, dx = new Bytes(r.part(spacing, spacing === 0 ? 0 : count * 4 * each)), given = spacing === 0 || dx.all.length < count * 4 * each ? undefined : Array.from({ length: count }, () => { const n = dx.signed32(); dx.skip((each - 1) * 4); return n })
    const own = said(data, options, wide), read = own === undefined && !wide && (options & byteOptions.glyphs) === 0 ? words.textOf(data, font.charset, given) : { text: own ?? '', steps: given }
    gdi.text({ text: read.text, x, y, steps: read.steps, box, behind: (options & byteOptions.behind) !== 0, cut: (options & byteOptions.cut) !== 0 })
    r.to(next)
  }
}
function brushOf(r: Bytes): Brush {
  const style = r.whole32(), colour = colourOf(r.whole32()), hatch = r.whole32()
  return style === 1 ? { kind: 'brush', look: 'none' } : style === 2 ? hatchBrush(hatch, colour) : { kind: 'brush', look: 'solid', colour }
}
function makeObject(gdi: Gdi, objects: Map<number, GdiObject>, type: number, r: Bytes): void {
  const number = r.whole32(), keep = (object: GdiObject): void => { if (objects.size < mostObjects) objects.set(number, object) }
  if (type === 38) { const style = r.whole32(), width = r.signed32(); r.skip(4); keep(penOf(style, width, colourOf(r.whole32()))) }
  else if (type === 39) keep(brushOf(r))
  else if (type === 82) { const look = logFont(r), family = untilZero(wideText(r.take(64))); keep({ kind: 'font', family, ...look }) }
  else if (type === 93 || type === 94) {
    const usage = r.whole32(), found = dibAt(r, [r.whole32(), r.whole32(), r.whole32(), r.whole32()], usage)?.dib
    if (found?.kind === 'pixels') keep({ kind: 'brush', look: 'tiles', pixels: found.pixels, twoColours: type === 93 }); else { gdi.out.note('A fill of small pictures in a metafile cannot be read'); keep({ kind: 'brush', look: 'solid', colour: '#C0C0C0' }) }
  } else if (type === 95) {
    const style = r.skip(16).whole32(), width = (style & 0x10000) === 0 ? r.whole32() * 0 : r.whole32(), brush = r.whole32(), colour = colourOf(r.whole32()), count = Math.min(r.skip(4).whole32(), 64), own = Array.from({ length: count }, () => r.whole32())
    keep(brush === 1 ? penOf(5, width, colour) : penOf(style, width, colour, own))
  } else keep({ kind: 'colours' })
}
function record(gdi: Gdi, objects: Map<number, GdiObject>, type: number, size: number, r: Bytes): void {
  const pair = (): readonly [number, number] => [r.signed32(), r.signed32()], box = (): Box => [r.signed32(), r.signed32(), r.signed32(), r.signed32()], matrix = (): Matrix => [r.real(), r.real(), r.real(), r.real(), r.real(), r.real()], { look } = gdi
  if (pictureRecords.has(type)) { drawEmfPicture(gdi, type, r); return }
  if (type >= 2 && type <= 8 || type >= 85 && type <= 92 || type === 56) { if (type === 56 || type === 92) mixedPoints(gdi, r, type === 92); else drawPoints(gdi, type, r); return }
  const painted = (what: Painted): void => { gdi.paintPath(what) }
  switch (type) {
    case 9: gdi.set({ size: pair() }); return
    case 10: gdi.set({ from: pair() }); return
    case 11: gdi.set({ room: pair() }); return
    case 12: gdi.set({ to: pair() }); return
    case 15: { const [x, y] = pair(); gdi.emit([{ kind: 'path', path: onePixel(gdi, x, y), fill: { kind: 'solid', colour: colourOf(r.whole32()) } }]); return }
    case 17: { const mode = r.whole32(); gdi.set(mode < 7 ? { mode } : { mode, size: look.mode < 7 ? [1, 1] : look.size, room: look.mode < 7 ? [1, 1] : look.room }); return }
    case 18: gdi.set({ opaque: r.whole32() === 2 }); return
    case 19: gdi.set({ evenOdd: r.whole32() === 1 }); return
    case 20: gdi.set({ rule: r.whole32() }); return
    case 22: gdi.set({ align: r.whole32() }); return
    case 24: gdi.set({ ink: colourOf(r.whole32()) }); return
    case 25: gdi.set({ paper: colourOf(r.whole32()) }); return
    case 26: gdi.moveClip(...pair()); return
    case 27: gdi.moveTo(...pair()); return
    case 29: gdi.clipBox(box(), 'without'); return
    case 30: gdi.clipBox(box(), 'both'); return
    case 31: case 32: { const [xn, xd] = pair(), [yn, yd] = pair(), was = type === 31 ? look.room : look.size, next = [scaled(was[0], xn, xd), scaled(was[1], yn, yd)] as const; gdi.set(type === 31 ? { room: next } : { size: next }); return }
    case 33: gdi.save(); return
    case 34: gdi.restore(r.signed32()); return
    case 35: gdi.set({ world: matrix(), turns: true }); return
    case 36: { const by = matrix(), how = r.whole32(); gdi.set({ turns: true, world: how === 1 ? [1, 0, 0, 1, 0, 0] : how === 2 ? then(by, look.world) : how === 3 ? then(look.world, by) : by }); return }
    case 37: { const number = r.whole32(); gdi.select(number >= 0x80000000 ? stockObject(number & 0xff) : objects.get(number)); return }
    case 38: case 39: case 49: case 82: case 93: case 94: case 95: case 99: case 122: makeObject(gdi, objects, type, r); return
    case 40: objects.delete(r.whole32()); return
    case 41: { const [x, y] = pair(), radius = r.whole32(), from = r.real(), sweep = r.real(); gdi.arcAt(x, y, radius, radius, -from, -sweep, 'to'); return }
    case 42: gdi.ellipse(box()); return
    case 43: gdi.box(box()); return
    case 44: gdi.roundBox(box(), ...pair()); return
    case 45: case 46: case 47: case 55: gdi.arc(box(), pair(), pair(), type === 45 ? 'arc' : type === 46 ? 'chord' : type === 47 ? 'pie' : 'to'); return
    case 54: gdi.lineTo(...pair()); return
    case 57: gdi.set({ clockwise: r.whole32() === 2 }); return
    case 59: gdi.beginPath(); return
    case 60: gdi.endPath(); return
    case 61: gdi.closeFigure(); return
    case 62: painted({ fill: true }); return
    case 63: painted({ fill: true, line: true }); return
    case 64: painted({ line: true }); return
    case 66: gdi.out.note('A line in a metafile that is used as a shape is drawn as a line'); return
    case 67: gdi.clipPath(joinings.get(r.whole32()) ?? 'instead'); return
    case 68: gdi.abortPath(); return
    case 71: case 72: case 74: {
      const long = r.to(24).whole32(), number = type === 74 ? 0 : r.whole32(), region = (r.skip(type === 72 ? 8 : 0), regionOf(r, long)), brush = type === 74 ? look.brush : objects.get(number) ?? stockObject(number & 0xff)
      if (region !== undefined && brush?.kind === 'brush') { if (type === 72) gdi.out.note('A border around an area in a metafile is not drawn'); else gdi.fillRegion(region, brush) }
      return
    }
    case 73: gdi.out.note('A part of a metafile that turns the colours under it is not drawn'); return
    case 75: { const long = r.whole32(), how = joinings.get(r.whole32()) ?? 'instead'; gdi.clipRegion(regionOf(r, long), how); return }
    case 83: case 84: case 96: case 97: case 108: drawText(gdi, type, r); return
    case 102: case 105: gdi.out.note('A part of a metafile that talks to a printer is not drawn'); return
    case 115: if (r.whole32() === 1) gdi.out.note('A metafile that is laid out from right to left is drawn from left to right'); return
    case 118: gdi.emit(meshMarks(r.to(24), gdi.matrix)); return
    case 53: case 110: gdi.out.note('A part of a metafile of a rare kind is not drawn'); return
    default: if (size > 8 && (type === 0 || type > 122)) gdi.out.note('A metafile has parts that we do not know')
  }
}
function mixedPoints(gdi: Gdi, r: Bytes, small: boolean): void {
  const count = r.to(24).whole32(), points = pointsIn(r, count, small)
  gdi.mixed(points, Array.from({ length: Math.min(points.length / 2, r.left) }, () => r.byte()))
}
function onePixel(gdi: Gdi, x: number, y: number): string {
  const [a, b, c, d, e, f] = gdi.matrix, dot = Math.abs(gdi.toPage[0])
  const left = Math.round((a * x + c * y + e) * 1000) / 1000, top = Math.round((b * x + d * y + f) * 1000) / 1000
  return `M${left} ${top}H${left + dot}V${top + dot}H${left}Z`
}

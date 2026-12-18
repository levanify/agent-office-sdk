import { hexOf } from '../pictures/bytes.ts'
import type { Instruction, Matrix } from '../model/drawing.ts'
import { blankPixels, type Pixels } from '../pictures/pixels.ts'
import { solid, undoOpacity, type Dib } from '../pictures/read-dib.ts'
import { acrossOf, downOf, same, straight, tidy } from './affine.ts'
import type { Clip, Collected, InsidePicture } from './collected.ts'

export interface RasterAsk { readonly picture: Dib | undefined; readonly from: readonly [number, number, number, number]; readonly box: Matrix; readonly clip: Clip; readonly rule: number; readonly opacity?: number; readonly keepsOpacity?: boolean; readonly ink?: string }
interface Held { readonly pixels: Pixels; readonly ask: RasterAsk }
const copy = 0xcc, and = 0x88, or = 0xee, either = 0x66, opposite = 0x33, inkWhereDark = 0xb8, inkWhereLight = 0xe2, patternAnd = 0xc0
const sameBox = (a: Matrix, b: Matrix): boolean => a.every((n, i) => Math.abs(n - (b[i] ?? 0)) < 0.01)
const changed = ({ width, height, data }: Pixels, change: (out: Uint8ClampedArray, from: Uint8ClampedArray, i: number) => void): Pixels => {
  const out = blankPixels(width, height)
  for (let i = 0; i < data.length; i += 4) change(out.data, data, i)
  return out
}
const put = (out: Uint8ClampedArray, i: number, r: number, g: number, b: number, a: number): void => { out[i] = r; out[i + 1] = g; out[i + 2] = b; out[i + 3] = a }
const darkened = (pixels: Pixels): Pixels => changed(pixels, (out, from, i) => {
  const r = from[i] ?? 0, g = from[i + 1] ?? 0, b = from[i + 2] ?? 0, least = Math.min(r, g, b), a = 255 - least
  put(out, i, a === 0 ? 0 : (r - least) * 255 / a, a === 0 ? 0 : (g - least) * 255 / a, a === 0 ? 0 : (b - least) * 255 / a, a)
})
const lightened = (pixels: Pixels): Pixels => changed(pixels, (out, from, i) => {
  const r = from[i] ?? 0, g = from[i + 1] ?? 0, b = from[i + 2] ?? 0, a = Math.max(r, g, b)
  put(out, i, a === 0 ? 0 : r * 255 / a, a === 0 ? 0 : g * 255 / a, a === 0 ? 0 : b * 255 / a, a)
})
const masked = (mask: Pixels, pixels: Pixels): Pixels => changed(pixels, (out, from, i) => { put(out, i, from[i] ?? 0, from[i + 1] ?? 0, from[i + 2] ?? 0, 255 - ((mask.data[i] ?? 0) + (mask.data[i + 1] ?? 0) + (mask.data[i + 2] ?? 0)) / 3) })
const negative = (pixels: Pixels): Pixels => changed(pixels, (out, from, i) => { put(out, i, 255 - (from[i] ?? 0), 255 - (from[i + 1] ?? 0), 255 - (from[i + 2] ?? 0), from[i + 3] ?? 0) })
const inked = (pixels: Pixels, colour: string, whereDark: boolean): Pixels => {
  const n = Number.parseInt(colour.slice(1), 16)
  return changed(pixels, (out, from, i) => { const light = from[i] ?? 0; put(out, i, n >> 16 & 255, n >> 8 & 255, n & 255, whereDark ? 255 - light : light) })
}
function cutOut(ask: RasterAsk): RasterAsk {
  const { picture, from: [x, y, width, height] } = ask
  if (picture?.kind !== 'pixels' || ask.rule === copy) return ask
  const { pixels } = picture
  if (![x, y, width, height].every(Number.isInteger) || x < 0 || y < 0 || width <= 0 || height <= 0 || x + width > pixels.width || y + height > pixels.height || width === pixels.width && height === pixels.height) return ask
  const out = blankPixels(width, height)
  for (let row = 0; row < height; row++) { const at = ((y + row) * pixels.width + x) * 4; out.data.set(pixels.data.subarray(at, at + width * 4), row * width * 4) }
  return { ...ask, from: [0, 0, width, height], picture: { ...picture, pixels: out } }
}
const sameSize = (a: Pixels, b: Pixels): boolean => a.width === b.width && a.height === b.height

export class RasterMarks {
  readonly #out: Collected
  #held: readonly Held[] = []
  constructor(out: Collected) { this.#out = out }
  readonly settle = (): void => {
    const held = this.#held
    this.#held = []
    for (const { pixels, ask } of held) {
      if (ask.rule === either) this.#out.note('A picture in a metafile that mixes with what lies under it is drawn on its own')
      this.#mark({ kind: 'pixels', pixels: ask.rule === and ? darkened(pixels) : lightened(pixels) }, pixels.width, pixels.height, ask)
    }
  }
  readonly draw = (given: RasterAsk): void => {
    const ask = cutOut(given), { picture, rule, keepsOpacity, ink } = ask
    if (picture === undefined) { this.#out.note('A picture inside a metafile cannot be read, and is left out'); return }
    if (picture.kind === 'file') { this.settle(); this.#mark(picture, picture.width, picture.height, ask); return }
    const { pixels } = picture
    if (picture.hasOpacity && keepsOpacity !== true) solid(pixels)
    else if (picture.hasOpacity) undoOpacity(pixels)
    const [last] = this.#held.slice(-1), joins = last !== undefined && sameBox(last.ask.box, ask.box) && sameSize(last.pixels, pixels)
    if (joins && last.ask.rule === and && (rule === or || rule === either)) {
      this.#held = []
      this.#mark({ kind: 'pixels', pixels: masked(last.pixels, pixels) }, pixels.width, pixels.height, ask)
      return
    }
    if (rule === either && last === undefined || rule === and && joins && last.ask.rule === either) { this.#held = [...this.#held, { pixels, ask }]; return }
    this.settle()
    if (rule === and || rule === either) { this.#held = [{ pixels, ask }]; return }
    const shown = rule === or ? lightened(pixels) : rule === opposite ? negative(pixels) : rule === inkWhereDark || rule === inkWhereLight ? inked(pixels, ink ?? '#000000', rule === inkWhereDark) : pixels
    if (![copy, or, opposite, inkWhereDark, inkWhereLight, patternAnd].includes(rule)) this.#out.note('A picture in a metafile that mixes with what lies under it is drawn on its own')
    this.#mark({ kind: 'pixels', pixels: shown }, pixels.width, pixels.height, ask)
  }
  #mark(picture: InsidePicture, width: number, height: number, { from: [left, top, wide, high], box, clip, opacity }: RasterAsk): void {
    const media = this.#out.keep(picture)
    if (width <= 0 || height <= 0) return
    const crop = { left: left / width, top: top / height, right: 1 - (left + wide) / width, bottom: 1 - (top + high) / height }, cropped = wide > 0 && high > 0 && Object.values(crop).some((n) => Math.abs(n) > 1e-6), more = { ...(cropped ? { crop } : {}), ...(opacity === undefined || opacity >= 1 ? {} : { opacity }) }
    const [a, b, c, d, e, f] = box, across = acrossOf(box), down = downOf(box)
    if (across <= 0 || down <= 0) return
    const mark: Instruction = straight(box) && a > 0 && d > 0
      ? { kind: 'picture', media, frame: { x: tidy(e), y: tidy(f), width: tidy(a), height: tidy(d) }, ...more }
      : { kind: 'group', matrix: [a / across, b / across, c / down, d / down, e, f], inside: [{ kind: 'picture', media, frame: { x: 0, y: 0, width: across, height: down }, ...more }] }
    this.#out.add(clip, [mark])
  }
}
function onlyColour({ data }: Pixels): string | undefined {
  for (let i = 0; i < data.length; i++) if (data[i] !== data[i & 3] || (i & 3) === 3 && data[i] !== 255) return undefined
  return hexOf(data[0] ?? 0, data[1] ?? 0, data[2] ?? 0)
}
export function tiles(out: Collected, clip: Clip, picture: InsidePicture, path: string, frame: { readonly x: number; readonly y: number; readonly width: number; readonly height: number }, each: { readonly width: number; readonly height: number }, matrix: Matrix = same): void {
  if (!(each.width > 0) || !(each.height > 0)) return
  const colour = picture.kind === 'pixels' ? onlyColour(picture.pixels) : undefined
  if (colour !== undefined) { out.add(clip, [{ kind: 'path', path, fill: { kind: 'solid', colour } }]); return }
  const enough = 60, most = 3_000, count = frame.width / each.width * (frame.height / each.height), wanted = Math.ceil(Math.sqrt(count / enough)), { media, times } = out.keepRepeated(picture, wanted), left = count / (times * times), larger = left > most ? Math.ceil(Math.sqrt(left / most)) : 1, width = each.width * times * larger, height = each.height * times * larger, inside: Instruction[] = []
  if (larger > 1) out.note('A fill of very many small tiles is drawn with larger tiles')
  for (let y = Math.floor(frame.y / height) * height; y < frame.y + frame.height; y += height) for (let x = Math.floor(frame.x / width) * width; x < frame.x + frame.width; x += width) inside.push({ kind: 'picture', media, frame: { x: tidy(x), y: tidy(y), width, height } })
  out.add(clip, [{ kind: 'clip', path, inside: matrix === same ? inside : [{ kind: 'group', matrix, inside }] }])
}

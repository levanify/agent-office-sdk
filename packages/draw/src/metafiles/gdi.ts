import type { Instruction, Matrix } from '../model/drawing.ts'
import { patternFill } from '../layout/fills.ts'
import { blankPixels, type Pixels } from '../pictures/pixels.ts'
import type { Dib } from '../pictures/read-dib.ts'
import { acrossOf, angleOn, arcPoints, boxPath, curvesPath, downOf, frameOf, linesPath, sizeOf, chained, tidy } from './affine.ts'
import { shifted, type Collected, type Joining } from './collected.ts'
import { firstLook, strokeOf, textAxes, windowOf, type GdiLook, type Pair } from './gdi-look.ts'
import type { Brush, GdiObject, Region } from './gdi-objects.ts'
import { RasterMarks, tiles, type RasterAsk } from './raster-marks.ts'
import type { Words } from './words.ts'

type Box = readonly [left: number, top: number, right: number, bottom: number]
export interface Painted { readonly fill?: boolean; readonly line?: boolean; readonly evenOdd?: boolean }
export interface TextAsk { readonly text: string; readonly x: number; readonly y: number; readonly steps?: readonly number[] | undefined; readonly box?: Box | undefined; readonly behind?: boolean; readonly cut?: boolean }
const mostSaved = 2_000, withCurrent = 1

export class Gdi {
  readonly out: Collected
  readonly words: Words
  readonly rasters: RasterMarks
  readonly #perMillimetre: Pair
  readonly #toPage: Matrix
  readonly #dot: number
  readonly #saved: GdiLook[] = []
  #look: GdiLook = firstLook()
  #matrix: Matrix | undefined
  #path: string | undefined
  #begun = false
  #quiet = false
  constructor(out: Collected, words: Words, toPage: Matrix, perMillimetre: Pair) {
    this.out = out
    this.words = words
    this.rasters = new RasterMarks(out)
    this.#toPage = toPage
    this.#dot = sizeOf(toPage)
    this.#perMillimetre = perMillimetre
  }
  get look(): GdiLook { return this.#look }
  get toPage(): Matrix { return this.#toPage }
  get matrix(): Matrix { return this.#matrix ??= chained(chained(this.#look.world, windowOf(this.#look, this.#perMillimetre)), this.#toPage) }
  readonly quieten = (quiet: boolean): void => { this.#quiet = quiet }
  readonly set = (change: Partial<GdiLook>): void => { this.#look = { ...this.#look, ...change }; this.#matrix = undefined }
  readonly save = (): void => { if (this.#saved.length < mostSaved) this.#saved.push(this.#look) }
  readonly restore = (which: number): void => {
    const keep = which < 0 ? this.#saved.length + which : which - 1, found = this.#saved[keep]
    if (found === undefined) return
    this.#saved.length = keep
    this.#look = found
    this.#matrix = undefined
  }
  readonly select = (object: GdiObject | undefined): void => {
    if (object === undefined) return
    if (object.kind === 'pen') this.set({ pen: object })
    else if (object.kind === 'brush') this.set({ brush: object })
    else if (object.kind === 'font') this.set({ font: object })
    else if (object.kind === 'region') this.clipRegion(object, 'instead')
  }
  readonly emit = (marks: readonly Instruction[]): void => { if (this.#quiet) return; this.rasters.settle(); this.out.add(this.#look.clip, marks) }

  #inkFor(colour: string): string | undefined {
    const { rule } = this.#look
    if (rule === 11) return undefined
    if (rule === 1 || rule === 16) return rule === 1 ? '#000000' : '#FFFFFF'
    if (rule !== 13 && rule !== 9) this.out.note('A metafile that mixes its colours with what lies under them is drawn without mixing')
    return colour
  }
  #filled(path: string, brush: Brush, evenOdd: boolean): void {
    const { paper, ink, opaque, clip } = this.#look
    if (brush.look === 'none' || path === '') return
    if (brush.look === 'solid') { const colour = this.#inkFor(brush.colour); if (colour !== undefined) this.emit([{ kind: 'path', path, fill: { kind: 'solid', colour }, ...(evenOdd ? { evenOdd } : {}) }]); return }
    if (this.#quiet) return
    this.rasters.settle()
    if (brush.look === 'hatch') { this.emit(patternFill(brush.name, path, frameOf(path), { fore: brush.colour, back: opaque ? paper : undefined })); return }
    const pixels = brush.twoColours ? twoInks(brush.pixels, ink, paper) : brush.pixels
    tiles(this.out, clip, { kind: 'pixels', pixels }, path, frameOf(path), { width: pixels.width * this.#dot, height: pixels.height * this.#dot })
  }
  readonly shape = (path: string, { fill = false, line = false, evenOdd = this.#look.evenOdd }: Painted): void => {
    if (path === '') return
    if (this.#path !== undefined) { this.#path += path; this.#begun = false; return }
    const { brush, pen } = this.#look, stroke = line ? strokeOf(pen, this.matrix, this.#dot) : undefined, ink = stroke === undefined ? undefined : this.#inkFor(stroke.colour), drawn = stroke === undefined || ink === undefined ? undefined : { ...stroke, colour: ink }
    if (fill && brush.look === 'solid' && drawn !== undefined) { const colour = this.#inkFor(brush.colour); if (colour !== undefined) { this.emit([{ kind: 'path', path, fill: { kind: 'solid', colour }, stroke: drawn, ...(evenOdd ? { evenOdd } : {}) }]); return } }
    if (fill) this.#filled(path, brush, evenOdd)
    if (drawn !== undefined) this.emit([{ kind: 'path', path, stroke: drawn }])
  }

  readonly beginPath = (): void => { this.#path = ''; this.#begun = false }
  readonly abortPath = (): void => { this.#path = undefined }
  #kept = ''
  readonly endPath = (): void => { this.#kept = this.#path ?? this.#kept; this.#path = undefined }
  readonly closeFigure = (): void => { if (this.#path !== undefined && this.#path !== '') { this.#path += 'Z'; this.#begun = false } }
  readonly paintPath = (painted: Painted): void => { const path = this.#kept; this.#kept = ''; this.shape(path, painted) }
  readonly clipPath = (how: Joining): void => { this.#clip(this.#kept, this.#look.evenOdd, how); this.#kept = '' }

  readonly moveTo = (x: number, y: number): void => { this.#look = { ...this.#look, x, y }; this.#begun = false }
  readonly lineTo = (x: number, y: number): void => {
    const { x: fromX, y: fromY } = this.#look
    this.#joined(linesPath(this.matrix, [fromX, fromY, x, y], false))
    this.#look = { ...this.#look, x, y }
  }
  #joined(path: string): void {
    if (this.#path === undefined) { this.shape(path, { line: true }); return }
    this.#path += this.#begun ? path.slice(path.search(/[LC]/)) : path
    this.#begun = true
  }
  readonly linesTo = (points: readonly number[]): void => { const { x, y } = this.#look; this.#joined(linesPath(this.matrix, [x, y, ...points], false)); this.#end(points) }
  readonly curvesTo = (points: readonly number[]): void => { const { x, y } = this.#look; this.#joined(curvesPath(this.matrix, [x, y, ...points])); this.#end(points) }
  #end(points: readonly number[]): void { const x = points.at(-2), y = points.at(-1); if (x !== undefined && y !== undefined) this.#look = { ...this.#look, x, y } }
  readonly lines = (points: readonly number[]): void => { this.shape(linesPath(this.matrix, points, false), { line: true }) }
  readonly polygons = (all: readonly (readonly number[])[]): void => { this.shape(all.map((points) => linesPath(this.matrix, points, true)).join(''), { fill: true, line: true }) }
  readonly curves = (points: readonly number[]): void => { this.shape(curvesPath(this.matrix, points), { line: true }) }
  readonly mixed = (points: readonly number[], kinds: readonly number[]): void => {
    let path = ''
    const word = (i: number): string => { const spot = linesPath(this.matrix, [points[i * 2] ?? 0, points[i * 2 + 1] ?? 0], false); return spot.slice(1) }
    for (let i = 0; i < kinds.length; i++) {
      const kind = kinds[i] ?? 0, what = kind & 6
      if (what === 6) path += `M${word(i)}`
      else if (what === 2) path += `${path === '' ? 'M' : 'L'}${word(i)}`
      else { path += `C${word(i)} ${word(i + 1)} ${word(i + 2)}`; i += 2 }
      if (((kinds[i] ?? 0) & 1) === 1) path += 'Z'
    }
    if (path.startsWith('M')) this.shape(path, { line: true })
    this.#end(points)
  }
  readonly box = ([left, top, right, bottom]: Box): void => { this.shape(boxPath(this.matrix, left, top, right, bottom), { fill: true, line: true }) }
  readonly ellipse = ([left, top, right, bottom]: Box): void => { this.shape(curvesPath(this.matrix, arcPoints((left + right) / 2, (top + bottom) / 2, Math.abs(right - left) / 2, Math.abs(bottom - top) / 2, 0, 360), true), { fill: true, line: true }) }
  readonly roundBox = ([left, top, right, bottom]: Box, wide: number, high: number): void => {
    const x1 = Math.min(left, right), x2 = Math.max(left, right), y1 = Math.min(top, bottom), y2 = Math.max(top, bottom), rx = Math.min(Math.abs(wide) / 2, (x2 - x1) / 2), ry = Math.min(Math.abs(high) / 2, (y2 - y1) / 2)
    const corners = [arcPoints(x2 - rx, y1 + ry, rx, ry, 270, 90), arcPoints(x2 - rx, y2 - ry, rx, ry, 0, 90), arcPoints(x1 + rx, y2 - ry, rx, ry, 90, 90), arcPoints(x1 + rx, y1 + ry, rx, ry, 180, 90)]
    this.shape(`${corners.map((points, i) => { const path = curvesPath(this.matrix, points); return i === 0 ? path : path.replace('M', 'L') }).join('')}Z`, { fill: true, line: true })
  }
  readonly arc = ([left, top, right, bottom]: Box, start: Pair, end: Pair, kind: 'arc' | 'to' | 'chord' | 'pie'): void => {
    const wide = Math.abs(right - left) / 2, high = Math.abs(bottom - top) / 2, x = (left + right) / 2, y = (top + bottom) / 2, from = angleOn(x, y, wide, high, ...start), to = angleOn(x, y, wide, high, ...end), [a, b, c, d] = this.matrix, backwards = a * d - b * c >= 0 !== this.#look.clockwise
    const raw = backwards ? from - to : to - from, turn = ((raw % 360) + 360) % 360
    this.arcAt(x, y, wide, high, from, (turn === 0 ? 360 : turn) * (backwards ? -1 : 1), kind)
  }
  readonly arcAt = (x: number, y: number, wide: number, high: number, from: number, sweep: number, kind: 'arc' | 'to' | 'chord' | 'pie'): void => {
    const points = arcPoints(x, y, wide, high, from, sweep), path = curvesPath(this.matrix, points), [firstX = 0, firstY = 0] = points
    if (kind === 'arc') { this.shape(path, { line: true }); return }
    if (kind === 'to') { const { x: nowX, y: nowY } = this.#look; this.#joined(linesPath(this.matrix, [nowX, nowY, firstX, firstY], false)); this.#look = { ...this.#look, x: firstX, y: firstY }; this.curvesTo(points.slice(2)); return }
    this.shape(kind === 'chord' ? `${path}Z` : `${linesPath(this.matrix, [x, y], false)}${path.replace('M', 'L')}Z`, { fill: true, line: true })
  }
  readonly fillBox = ([left, top, right, bottom]: Box, rule: number): void => {
    const path = boxPath(this.matrix, left, top, right, bottom), { brush } = this.#look
    if (rule === 0xaa) return
    if (rule === 0 || rule === 0xff) { this.emit([{ kind: 'path', path, fill: { kind: 'solid', colour: rule === 0 ? '#000000' : '#FFFFFF' } }]); return }
    if (rule === 0x55) { this.out.note('A part of a metafile that turns the colours under it is not drawn'); return }
    if (rule !== 0xf0 && rule !== 0xa0) this.out.note('A metafile that mixes its colours with what lies under them is drawn without mixing')
    this.#filled(path, brush, false)
  }
  readonly region = ({ boxes }: Region): string => boxes.map(([left, top, right, bottom]) => boxPath(this.#toPage, left, top, right, bottom)).join('')
  readonly fillRegion = (region: Region, brush: Brush): void => { this.#filled(this.region(region), brush, false) }
  readonly outline = (path: string, brush: Brush): void => { this.#filled(path, brush, true) }

  #clip(path: string, evenOdd: boolean, how: Joining): void { this.#look = { ...this.#look, clip: this.out.joined(this.#look.clip, { path, evenOdd }, how) } }
  readonly clipBox = ([left, top, right, bottom]: Box, how: 'both' | 'without'): void => { this.#clip(boxPath(this.matrix, left, top, right, bottom), false, how) }
  readonly clipRegion = (region: Region | undefined, how: Joining): void => { if (region === undefined) this.#look = { ...this.#look, clip: [] }; else this.#clip(this.region(region), false, how) }
  readonly moveClip = (x: number, y: number): void => { const [a, b, c, d] = this.matrix; this.#look = { ...this.#look, clip: shifted(this.#look.clip, a * x + c * y, b * x + d * y) } }

  readonly raster = (picture: Dib | undefined, from: RasterAsk['from'], [x, y, width, height]: readonly [number, number, number, number], rule: number, more: Pick<RasterAsk, 'opacity' | 'keepsOpacity'> = {}): void => {
    if (this.#quiet || rule === 0xaa) return
    const { clip, brush } = this.#look
    this.rasters.draw({ picture, from, box: chained([width, 0, 0, height, x, y], this.matrix), clip, rule, ink: brush.look === 'solid' || brush.look === 'hatch' ? brush.colour : '#000000', ...more })
  }
  readonly text = ({ text, x, y, steps, box, behind = false, cut = false }: TextAsk): void => {
    const { font, align, ink, paper, opaque, x: penX, y: penY, clip } = this.#look, current = (align & withCurrent) !== 0, fromX = current ? penX : x, fromY = current ? penY : y
    if (behind && box !== undefined) this.emit([{ kind: 'path', path: boxPath(this.matrix, ...box), fill: { kind: 'solid', colour: paper } }])
    if (text === '') return
    const key = this.words.keyOf(font.family, font.bold, font.italic), axes = textAxes(this.#look, windowOf(this.#look, this.#perMillimetre), this.#toPage), tall = downOf(axes), wide = acrossOf(axes), size = (font.height > 0 ? font.height / this.words.heightOf(key) : font.height === 0 ? 12 : -font.height) * tall
    if (!(tall > 0) || !(wide > 0) || !(size > 0)) return
    const wanted = font.width === 0 ? 1 : Math.abs(font.width) * wide / (this.words.usualWidth(key) * size), natural = this.#look.turns && font.width === 0 ? wide / tall : 1, ratio = font.width === 0 ? natural : Math.abs(wanted - 1) < 0.04 ? 1 : wanted, [a, b, c, d] = axes, [ma, mb, mc, md, me, mf] = this.matrix
    const matrix: Matrix = [a / wide * ratio, b / wide * ratio, c / tall, d / tall, ma * fromX + mc * fromY + me, mb * fromX + md * fromY + mf], across = (align & 6) === 6 ? 'centre' : (align & 6) === 2 ? 'right' : 'left', down = (align & 24) === 24 ? 'baseline' : (align & 24) === 8 ? 'bottom' : 'top'
    const drawn = this.words.draw(text, { font: key, size, underline: font.underline, strike: font.strike, colour: ink }, { matrix, across, down, steps: steps?.map((n) => n * wide / ratio) })
    const marks: Instruction[] = []
    if (opaque && !(behind && box !== undefined) && drawn.width > 0) marks.push({ kind: 'path', path: linesPath(matrix, [drawn.left, drawn.above, drawn.left + drawn.width, drawn.above, drawn.left + drawn.width, drawn.below, drawn.left, drawn.below], true), fill: { kind: 'solid', colour: paper } })
    marks.push(...drawn.marks)
    if (!this.#quiet && marks.length > 0) { this.rasters.settle(); this.out.add(cut && box !== undefined ? this.out.joined(clip, { path: boxPath(this.matrix, ...box), evenOdd: false }, 'both') : clip, marks) }
    if (current && across !== 'centre') { const along = drawn.width * ratio / wide * (across === 'right' ? -1 : 1), turn = textAxes({ ...this.#look, world: [1, 0, 0, 1, 0, 0] }, [1, 0, 0, 1, 0, 0], [1, 0, 0, 1, 0, 0]); this.#look = { ...this.#look, x: tidy(fromX + turn[0] * along), y: tidy(fromY + turn[1] * along) } }
  }
}
function twoInks({ width, height, data }: Pixels, ink: string, paper: string): Pixels {
  const out = blankPixels(width, height), [dark, light] = [ink, paper].map((c) => Number.parseInt(c.slice(1), 16))
  for (let i = 0; i < data.length; i += 4) { const colour = (data[i] ?? 0) > 127 ? light ?? 0 : dark ?? 0; out.data[i] = colour >> 16 & 255; out.data[i + 1] = colour >> 8 & 255; out.data[i + 2] = colour & 255; out.data[i + 3] = 255 }
  return out
}

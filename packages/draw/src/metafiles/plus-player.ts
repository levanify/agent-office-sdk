import { patternFill } from '../layout/fills.ts'
import { cosine, sine } from '../layout/turning.ts'
import type { Instruction, Matrix, Paint, Stroke } from '../model/drawing.ts'
import { Bytes, wideText } from '../pictures/bytes.ts'
import { acrossOf, arcPoints, boxPath, curvesPath, downOf, frameOf, linesPath, same, sizeOf, chained, tidy, undone } from './affine.ts'
import { shifted, type Clip, type Collected, type InsidePicture, type Joining } from './collected.ts'
import type { Gdi } from './gdi.ts'
import { inkOf, matrixIn, plusObject, plusPoints, type PlusBrush, type PlusFont, type PlusObject, type PlusPath, type PlusPen, type PlusRegionPart } from './plus-objects.ts'
import type { PlusRecords } from './read-emf.ts'
import { tiles } from './raster-marks.ts'
import type { DrawnWords, WordPlace } from './words.ts'

type Four = readonly [number, number, number, number]
export interface NestedDrawing { readonly width: number; readonly height: number; readonly marks: readonly Instruction[]; readonly inside: ReadonlyMap<string, InsidePicture>; readonly notes: readonly string[] }
interface PlusLook { readonly world: Matrix; readonly page: Matrix; readonly clip: Clip }
const joinings: readonly Joining[] = ['instead', 'both', 'either', 'only_one', 'without'], mostObjectBytes = 300_000_000, mostSaved = 2_000
const { getGdi, object } = { getGdi: 0x4004, object: 0x4008 } as const

export class PlusPlayer implements PlusRecords {
  readonly #gdi: Gdi
  readonly #out: Collected
  readonly #nested: (bytes: Uint8Array) => NestedDrawing | undefined
  readonly #paper: string
  readonly #objects = new Map<number, PlusObject>()
  readonly #saved = new Map<number, PlusLook>()
  #look: PlusLook = { world: same, page: same, clip: [] }
  #lends = false
  #dots = 96
  #parts: { readonly id: number; readonly pieces: readonly Uint8Array[]; readonly size: number } | undefined
  constructor(gdi: Gdi, paper: string, nested: (bytes: Uint8Array) => NestedDrawing | undefined) { this.#gdi = gdi; this.#out = gdi.out; this.#paper = paper; this.#nested = nested }
  get lendsGdi(): boolean { return this.#lends }
  get #matrix(): Matrix { return chained(chained(this.#look.world, this.#look.page), this.#gdi.toPage) }
  readonly play = (bytes: Uint8Array): void => {
    for (let at = 0; at + 12 <= bytes.length && !this.#out.full;) {
      const head = new Bytes(bytes).to(at), type = head.whole16(), flags = head.whole16(), size = head.whole32(), long = head.whole32()
      if (size < 12 || at + size > bytes.length) { this.#out.note('A damaged metafile is drawn up to where it breaks'); return }
      this.#lends = type === getGdi
      if (type === object) this.#keep(flags, bytes.subarray(at + 12, at + 12 + Math.min(long, size - 12))); else this.#record(type - 0x4000, flags, new Bytes(bytes.subarray(at + 12, at + size)))
      at += size
    }
  }
  #keep(flags: number, data: Uint8Array): void {
    const id = flags & 0x7fff
    let whole = data
    if ((flags & 0x8000) !== 0) {
      const total = new Bytes(data).whole32(), part = data.subarray(4)
      const had = this.#parts?.id === id ? this.#parts : { pieces: [], size: 0 }, parts = { id, pieces: [...had.pieces, part], size: had.size + part.length }
      this.#parts = parts
      if (parts.size < total || total > mostObjectBytes) return
      whole = new Uint8Array(parts.size)
      let at = 0
      for (const piece of parts.pieces) { whole.set(piece, at); at += piece.length }
    }
    this.#parts = undefined
    const made = plusObject(id >> 8, whole)
    if (made === undefined) this.#objects.delete(id & 255); else this.#objects.set(id & 255, made)
  }
  #add(marks: readonly Instruction[]): void { this.#gdi.rasters.settle(); this.#out.add(this.#look.clip, marks) }

  #brush(flags: number, number: number): PlusBrush | undefined {
    if ((flags & 0x8000) !== 0) return { kind: 'brush', look: 'solid', ...inkOf(number) }
    const found = this.#objects.get(number)
    return found?.kind === 'brush' ? found : undefined
  }
  #paint(brush: PlusBrush): Paint | undefined {
    const spot = ([a, b, c, d, e, f]: Matrix, x: number, y: number): readonly [number, number] => [tidy(a * x + c * y + e), tidy(b * x + d * y + f)]
    if (brush.look === 'solid') return { kind: 'solid', colour: brush.colour, ...(brush.opacity >= 1 ? {} : { opacity: brush.opacity }) }
    if (brush.look === 'line') {
      const all = chained(brush.matrix, this.#matrix), [x, y, width, height] = brush.box, [fromX, fromY] = spot(all, x, y), [farX, farY] = spot(all, x + width, y), [downX, downY] = spot(all, x, y + height), nx = -(downY - fromY), ny = downX - fromX, long = nx * nx + ny * ny, share = long === 0 ? 0 : ((farX - fromX) * nx + (farY - fromY) * ny) / long
      return { kind: 'linear', from: [fromX, fromY], to: long === 0 ? [farX, farY] : [fromX + nx * share, fromY + ny * share], stops: brush.stops }
    }
    if (brush.look === 'round') {
      const all = chained(brush.matrix, this.#matrix), centre = spot(all, ...brush.centre)
      let far = 0
      for (let i = 0; i + 1 < brush.edge.length; i += 2) { const [x, y] = spot(all, brush.edge[i] ?? 0, brush.edge[i + 1] ?? 0); far = Math.max(far, (x - centre[0]) * (x - centre[0]) + (y - centre[1]) * (y - centre[1])) }
      this.#out.note('A gradient that follows a shape in a metafile is drawn as a round one')
      return { kind: 'radial', centre, radius: Math.max(0.01, Math.sqrt(far)), stops: brush.stops }
    }
    return undefined
  }
  #fill(path: string, brush: PlusBrush | undefined, evenOdd = true): void {
    if (path === '' || brush === undefined) return
    if (brush.look === 'hatch') { this.#add(patternFill(brush.name, path, frameOf(path), { fore: brush.fore.colour, back: brush.back.opacity > 0 ? brush.back.colour : undefined, opacity: brush.fore.opacity })); return }
    if (brush.look === 'tiles') {
      const { image } = brush, matrix = chained(brush.matrix, this.#matrix), back = undone(matrix)
      if (image.look !== 'picture' || back === undefined) { this.#out.note('A fill of small pictures in a metafile cannot be read'); return }
      const { x, y, width, height } = frameOf(path), frame = frameOf(linesPath(back, [x, y, x + width, y, x + width, y + height, x, y + height], true))
      this.#gdi.rasters.settle()
      tiles(this.#out, this.#look.clip, image.dib.kind === 'pixels' ? { kind: 'pixels', pixels: image.dib.pixels } : { kind: 'file', bytes: image.dib.bytes }, path, frame, image, matrix)
      return
    }
    const paint = this.#paint(brush)
    if (paint !== undefined) this.#add([{ kind: 'path', path, fill: paint, ...(evenOdd ? { evenOdd } : {}) }])
  }
  #unit(unit: number): number { return unit === 3 ? this.#dots / 72 : unit === 4 ? this.#dots : unit === 5 ? this.#dots / 300 : unit === 6 ? this.#dots / 25.4 : 1 }
  #stroke({ width, unit, brush, cap, join, dash, marked }: PlusPen): Stroke | undefined {
    const dot = sizeOf(this.#gdi.toPage), wide = Math.max(dot, width * (unit === 0 ? sizeOf(this.#matrix) : this.#unit(unit) * dot)), ink = brush.look === 'solid' ? brush : brush.look === 'hatch' ? brush.fore : brush.look === 'tiles' ? undefined : brush.stops[0]
    if (marked) this.#out.note('The ends of a line in a metafile are drawn without their arrows')
    if (brush.look !== 'solid') this.#out.note('A line with a pattern or gradient in a metafile is drawn in one colour')
    return ink === undefined ? undefined : { colour: ink.colour, width: wide, cap, join, ...(ink.opacity >= 1 ? {} : { opacity: ink.opacity }), ...(dash.length === 0 ? {} : { dash: dash.map((n) => n * wide) }) }
  }
  #line(path: string, number: number): void {
    const pen = this.#objects.get(number & 255), stroke = pen?.kind === 'pen' ? this.#stroke(pen) : undefined
    if (stroke !== undefined && path !== '') this.#add([{ kind: 'path', path, stroke }])
  }
  #path({ points, types }: PlusPath): string {
    const matrix = this.#matrix
    let path = ''
    const word = (i: number): string => linesPath(matrix, [points[i * 2] ?? 0, points[i * 2 + 1] ?? 0], false).slice(1)
    for (let i = 0; i * 2 < points.length; i++) {
      const kind = (types[i] ?? 0) & 7
      if (kind === 0 || path === '') path += `M${word(i)}`
      else if (kind === 3 && i * 2 + 5 < points.length) { path += `C${word(i)} ${word(i + 1)} ${word(i + 2)}`; i += 2 } else path += `L${word(i)}`
      if (((types[i] ?? 0) & 0x80) !== 0) path += 'Z'
    }
    return path
  }
  #curve(points: readonly number[], tension: number, closed: boolean): string {
    const count = points.length / 2, out = [points[0] ?? 0, points[1] ?? 0], at = (i: number, part: number): number => { const n = closed ? (i + count) % count : Math.min(count - 1, Math.max(0, i)); return points[n * 2 + part] ?? 0 }, by = tension / 3
    for (let i = 0; i < (closed ? count : count - 1); i++) for (const [n, side] of [[i, 1], [i + 1, -1], [i + 1, 0]] as const) for (const part of [0, 1]) out.push(at(n, part) + side * by * (at(n + 1, part) - at(n - 1, part)))
    return curvesPath(this.#matrix, out, closed)
  }
  #region(part: PlusRegionPart, depth = 0): Clip {
    switch (part.how) {
      case 'all': return []
      case 'nothing': return [{ path: '', evenOdd: false }]
      case 'box': { const [x, y, width, height] = part.box; return [{ path: boxPath(this.#matrix, x, y, x + width, y + height), evenOdd: false }] }
      case 'path': return [{ path: this.#path(part.path), evenOdd: true }]
      case 'joined': { const [first, second] = [this.#region(part.first, depth + 1), this.#region(part.second, depth + 1)], swaps = part.by === 5; return this.#joined(swaps ? second : first, swaps ? first : second, part.by === 5 ? 'without' : joinings[part.by] ?? 'both') }
    }
  }
  #joined(clip: Clip, by: Clip, how: Joining): Clip {
    const [only] = by
    if (only === undefined) return how === 'both' ? clip : how === 'instead' || how === 'either' ? [] : [{ path: '', evenOdd: false }]
    if (how === 'instead') return by
    if (only.path === '') return how === 'both' ? by : clip
    if (how === 'either' && clip[0]?.path === '') return by
    if (how === 'both') return [...clip, ...by].slice(-12)
    if (by.length > 1) this.#out.note('A part of a metafile with a complicated outline is cut differently')
    return this.#out.joined(clip, only, how)
  }
  #cut(by: Clip, flags: number): void { const how = flags >> 8 & 15; this.#look = { ...this.#look, clip: how === 5 ? this.#joined(by, this.#look.clip, 'without') : this.#joined(this.#look.clip, by, joinings[how] ?? 'both') } }

  #picture(number: number, from: Four, box: Matrix): void {
    const image = this.#objects.get(number & 255)
    if (image?.kind !== 'image' || image.look === 'broken') { this.#out.note('A picture inside a metafile cannot be read, and is left out'); return }
    if (image.look === 'picture') { this.#gdi.rasters.draw({ picture: image.dib, from, box: chained(box, this.#matrix), clip: this.#look.clip, rule: 0xcc, keepsOpacity: true }); return }
    const inner = this.#nested(image.bytes)
    if (inner === undefined) { this.#out.note('A metafile inside a metafile cannot be read, and is left out'); return }
    inner.notes.forEach(this.#out.note)
    this.#add([{ kind: 'group', matrix: chained([1 / inner.width, 0, 0, 1 / inner.height, 0, 0], chained(box, this.#matrix)), inside: this.#out.adopted(inner.marks, inner.inside) }])
  }
  #words(text: string, font: PlusFont, brush: PlusBrush | undefined, matrix: Matrix, x: number, y: number, place: Pick<WordPlace, 'across' | 'down'>, steps?: readonly number[]): DrawnWords | undefined {
    const paint = brush === undefined ? undefined : this.#paint(brush), ink = brush?.look === 'hatch' ? brush.fore : paint === undefined ? undefined : paint.kind === 'solid' ? paint : paint.stops[0], tall = downOf(matrix), wide = acrossOf(matrix), [a, b, c, d, e, f] = matrix
    if (ink === undefined || tall <= 0 || wide <= 0) return undefined
    const { words } = this.#gdi, size = font.size * this.#unit(font.unit) * tall, drawn = words.draw(text, { font: words.keyOf(font.family, font.bold, font.italic), size, underline: font.underline, strike: font.strike, colour: ink.colour, ...(ink.opacity === undefined || ink.opacity >= 1 ? {} : { opacity: ink.opacity }) }, { matrix: [a / tall, b / tall, c / tall, d / tall, a * x + c * y + e, b * x + d * y + f], ...place, steps: steps?.map((n) => n * tall) })
    this.#add(drawn.marks)
    return drawn
  }
  #glyphs(flags: number, r: Bytes): void {
    const font = this.#objects.get(flags & 255), brush = this.#brush(flags, r.whole32()), options = r.whole32(), turned = r.whole32() !== 0, count = Math.min(r.whole32(), Math.floor(r.left / 2)), letters = r.take(count * 2), points = plusPoints(r, count, 0), matrix = turned ? matrixIn(r) : same
    if (font?.kind !== 'font') return
    const text = (options & 1) !== 0 ? wideText(letters) : this.#gdi.words.fromGlyphs(Array.from(wideText(letters), (c) => c.charCodeAt(0)), font.family)
    if (text === undefined) return
    const all = chained(matrix, this.#matrix), [x = 0, y = 0] = points, plain = { across: 'left', down: 'baseline' } as const, level = points.every((n, i) => i % 2 === 0 || Math.abs(n - y) < 0.01), free = (options & 4) !== 0
    if (free || level && points.every((n, i) => i % 2 === 1 || i < 2 || n >= (points[i - 2] ?? 0))) { this.#words(text, font, brush, all, x, y, plain, free ? undefined : Array.from({ length: count }, (_, i) => (i + 1 < count ? (points[i * 2 + 2] ?? 0) - (points[i * 2] ?? 0) : font.size * this.#unit(font.unit) * 0.5))); return }
    for (let i = 0; i < count; i++) this.#words(text.charAt(i), font, brush, all, points[i * 2] ?? 0, points[i * 2 + 1] ?? 0, plain)
  }
  #string(flags: number, r: Bytes): void {
    const font = this.#objects.get(flags & 255), brush = this.#brush(flags, r.whole32()), format = this.#objects.get(r.whole32()), long = Math.min(r.whole32(), 32_000), [x, y, width, height] = [r.real(), r.real(), r.real(), r.real()], text = wideText(r.take(long * 2)), laid = format?.kind === 'format' ? format : { across: 0, down: 0, wraps: true, upright: false }
    if (font?.kind !== 'font') return
    if (laid.upright) this.#out.note('Upright words in a metafile are drawn lying')
    const { words } = this.#gdi, key = words.keyOf(font.family, font.bold, font.italic), size = font.size * this.#unit(font.unit), lines: string[] = [], step = words.heightOf(key) * size, pad = size / 6
    for (const part of text.replace(/\r/g, '').split('\n')) {
      let line = ''
      for (const word of part.split(/(?<=[ -])/)) { if (laid.wraps && width > 0 && line !== '' && words.width((line + word).trimEnd(), key) * size > width - pad * 2 + 0.01) { lines.push(line.trimEnd()); line = word } else line += word }
      lines.push(line)
    }
    const across = laid.across === 1 ? 'centre' : laid.across === 2 ? 'right' : 'left', left = laid.across === 1 ? x + width / 2 : laid.across === 2 ? x + width - pad : x + pad, top = height > 0 ? y + (height - lines.length * step) * (laid.down === 1 ? 0.5 : laid.down === 2 ? 1 : 0) : y
    lines.forEach((line, i) => { this.#words(line, font, brush, this.#matrix, left, top + i * step, { across, down: 'top' }) })
  }
  #turn(flags: number, by: Matrix): void { const { world } = this.#look; this.#look = { ...this.#look, world: (flags & 0x2000) !== 0 ? chained(world, by) : chained(by, world) } }
  #record(type: number, flags: number, r: Bytes): void {
    const small = (flags & 0x4000) !== 0, box = (): Four => (small ? [r.signed16(), r.signed16(), r.signed16(), r.signed16()] : [r.real(), r.real(), r.real(), r.real()]), points = (): readonly number[] => plusPoints(r, r.whole32(), flags)
    const boxes = (): string => Array.from({ length: Math.min(r.whole32(), Math.ceil(r.left / (small ? 8 : 16))) }, () => { const [x, y, width, height] = box(); return boxPath(this.#matrix, x, y, x + width, y + height) }).join('')
    const round = (from: number, sweep: number, [x, y, width, height]: Four): readonly number[] => arcPoints(x + width / 2, y + height / 2, width / 2, height / 2, from, sweep), pie = (from: number, sweep: number, at: Four): string => `${linesPath(this.#matrix, [at[0] + at[2] / 2, at[1] + at[3] / 2], false)}${curvesPath(this.#matrix, round(from, sweep, at)).replace('M', 'L')}Z`
    switch (type) {
      case 0x01: { this.#dots = Math.min(5_000, Math.max(20, (r.skip(8), r.whole32()))); return }
      case 0x09: { const ink = inkOf(r.whole32()); if (ink.opacity > 0) this.#add([{ kind: 'path', path: this.#paper, fill: { kind: 'solid', ...ink } }]); return }
      case 0x0a: { const brush = this.#brush(flags, r.whole32()); this.#fill(boxes(), brush, false); return }
      case 0x0b: this.#line(boxes(), flags); return
      case 0x0c: { const brush = this.#brush(flags, r.whole32()); this.#fill(linesPath(this.#matrix, points(), true), brush); return }
      case 0x0d: this.#line(linesPath(this.#matrix, points(), (flags & 0x2000) !== 0), flags); return
      case 0x0e: { const brush = this.#brush(flags, r.whole32()); this.#fill(curvesPath(this.#matrix, round(0, 360, box()), true), brush); return }
      case 0x0f: this.#line(curvesPath(this.#matrix, round(0, 360, box()), true), flags); return
      case 0x10: { const brush = this.#brush(flags, r.whole32()), from = r.real(), sweep = r.real(); this.#fill(pie(from, sweep, box()), brush); return }
      case 0x11: { const from = r.real(), sweep = r.real(); this.#line(pie(from, sweep, box()), flags); return }
      case 0x12: { const from = r.real(), sweep = r.real(); this.#line(curvesPath(this.#matrix, round(from, sweep, box())), flags); return }
      case 0x13: { const brush = this.#brush(flags, r.whole32()), region = this.#objects.get(flags & 255); if (region?.kind !== 'region') return; const { clip } = this.#look; this.#look = { ...this.#look, clip: this.#joined(clip, this.#region(region.part), 'both') }; this.#fill(this.#paper, brush, false); this.#look = { ...this.#look, clip }; return }
      case 0x14: { const brush = this.#brush(flags, r.whole32()), path = this.#objects.get(flags & 255); if (path?.kind === 'path') this.#fill(this.#path(path), brush); return }
      case 0x15: { const pen = r.whole32(), path = this.#objects.get(flags & 255); if (path?.kind === 'path') this.#line(this.#path(path), pen); return }
      case 0x16: { const brush = this.#brush(flags, r.whole32()), tension = r.real(); this.#fill(this.#curve(points(), tension, true), brush); return }
      case 0x17: { const tension = r.real(); this.#line(this.#curve(points(), tension, true), flags); return }
      case 0x18: { const tension = r.real(), from = r.whole32(), count = r.whole32(), all = points(); this.#line(this.#curve(all.slice(from * 2, (from + count + 1) * 2), tension, false), flags); return }
      case 0x19: this.#line(curvesPath(this.#matrix, points()), flags); return
      case 0x1a: { const from: Four = [r.skip(8).real(), r.real(), r.real(), r.real()], [x, y, width, height] = box(); this.#picture(flags, from, [width, 0, 0, height, x, y]); return }
      case 0x1b: { const from: Four = [r.skip(8).real(), r.real(), r.real(), r.real()], [x1 = 0, y1 = 0, x2 = 0, y2 = 0, x3 = 0, y3 = 0] = points(); this.#picture(flags, from, [x2 - x1, y2 - y1, x3 - x1, y3 - y1, x1, y1]); return }
      case 0x1c: this.#string(flags, r); return
      case 0x25: if (this.#saved.size < mostSaved) this.#saved.set(r.whole32(), this.#look); return
      case 0x26: case 0x29: { const found = this.#saved.get(r.whole32()); if (found !== undefined) this.#look = found; return }
      case 0x27: { const [x, y, width, height] = box(), [fromX, fromY, wide, high] = box(); this.#saved.set(r.whole32(), this.#look); const { world } = this.#look, by = this.#unit(flags & 255); if (wide !== 0 && high !== 0) this.#look = { ...this.#look, world: chained([width / wide / by, 0, 0, height / high / by, x - fromX * width / wide, y - fromY * height / high], world) }; return }
      case 0x28: if (this.#saved.size < mostSaved) this.#saved.set(r.whole32(), this.#look); return
      case 0x2a: this.#look = { ...this.#look, world: matrixIn(r) }; return
      case 0x2b: this.#look = { ...this.#look, world: same }; return
      case 0x2c: this.#turn(flags, matrixIn(r)); return
      case 0x2d: this.#turn(flags, [1, 0, 0, 1, r.real(), r.real()]); return
      case 0x2e: this.#turn(flags, [r.real(), 0, 0, r.real(), 0, 0]); return
      case 0x2f: { const degrees = r.real(), c = cosine(degrees), s = sine(degrees); this.#turn(flags, [c, s, -s, c, 0, 0]); return }
      case 0x30: { const by = r.real() * this.#unit(flags & 255); this.#look = { ...this.#look, page: [by, 0, 0, by, 0, 0] }; return }
      case 0x31: this.#look = { ...this.#look, clip: [] }; return
      case 0x32: { const [x, y, width, height] = [r.real(), r.real(), r.real(), r.real()]; this.#cut([{ path: boxPath(this.#matrix, x, y, x + width, y + height), evenOdd: false }], flags); return }
      case 0x33: { const path = this.#objects.get(flags & 255); if (path?.kind === 'path') this.#cut([{ path: this.#path(path), evenOdd: true }], flags); return }
      case 0x34: { const region = this.#objects.get(flags & 255); if (region?.kind === 'region') this.#cut(this.#region(region.part), flags); return }
      case 0x35: { const x = r.real(), y = r.real(), [a, b, c, d] = this.#matrix; this.#look = { ...this.#look, clip: shifted(this.#look.clip, a * x + c * y, b * x + d * y) }; return }
      case 0x36: this.#glyphs(flags, r); return
      case 0x37: case 0x38: this.#out.note('A part of a metafile with an effect is drawn without the effect')
    }
  }
}

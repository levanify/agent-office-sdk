import type { Element } from '@office/ooxml'
import { attribute, child } from '@office/ooxml'
import { headKinds, withHeads, type Head, type HeadSize } from '../layout/arrow-heads.ts'
import type { Instruction, Stroke } from '../model/drawing.ts'
import type { Dots, Group, Line } from './chart-spec.ts'
import { numberAt, stackOf } from './chart-scales.ts'
import type { Asked } from './draw-data-labels.ts'
import type { Drawn, Mark } from './draw-bars.ts'
import { solidPaint, strokeOf, flatFill, type LookPainter } from './paint-looks.ts'
import { at, type PlotSpace, type Side } from './plot-space.ts'
import { hasLine, looksOf, symbolOf, symbolPath, symbolSize, circle, type SeriesLooks } from './point-looks.ts'
import { themeShade } from './theme-colours.ts'

interface Spot { readonly x: number; readonly y: number; readonly row: number; readonly key: number }
const beside = (p: Spot, far: number, place: string): Asked => place === 't' ? { x: p.x, y: p.y - far, across: 'middle', down: 'end' } : place === 'b' ? { x: p.x, y: p.y + far, across: 'middle', down: 'start' } : place === 'l' ? { x: p.x - far - 2, y: p.y, across: 'end', down: 'middle' } : place === 'ctr' ? { x: p.x, y: p.y, across: 'middle', down: 'middle' } : { x: p.x + far + 2, y: p.y, across: 'start', down: 'middle' }
const line = (spots: readonly Spot[], smooth: boolean): string => spots.map((p, i) => {
  if (i === 0) return `M${p.x} ${p.y}`
  const a = spots[i - 1] ?? p
  if (!smooth) return `L${p.x} ${p.y}`
  const before = spots[i - 2] ?? a, after = spots[i + 1] ?? p
  return `C${a.x + (p.x - before.x) / 6} ${a.y + (p.y - before.y) / 6} ${p.x - (after.x - a.x) / 6} ${p.y - (after.y - a.y) / 6} ${p.x} ${p.y}`
}).join('')
export function symbolAt(marker: Element | undefined, symbol: string, p: { readonly x: number; readonly y: number }, usual: ReturnType<SeriesLooks['point']>['usual'], looks: LookPainter): readonly Instruction[] {
  const size = symbolSize(marker), shape = symbolPath(symbol, p.x, p.y, size)
  if (shape === undefined) return []
  const look = child(marker, 'c:spPr'), stroke = strokeOf(look, looks.theme, { line: usual }), fill = shape.open ? undefined : flatFill(look, looks.theme, usual)
  return fill === undefined && stroke === undefined ? [] : [{ kind: 'path', path: shape.path, ...(fill === undefined ? {} : { fill: solidPaint(fill) }), ...(stroke === undefined ? {} : { stroke }) }]
}
const headIn = (pen: Element | undefined, end: 'a:headEnd' | 'a:tailEnd'): Head | undefined => {
  const e = child(pen, end), size = (name: string): HeadSize => { const said = attribute(e, name); return said === 'sm' || said === 'lg' ? said : 'med' }, kind = headKinds.find((k) => k === attribute(e, 'type'))
  return kind === undefined ? undefined : { kind, width: size('w'), length: size('len') }
}
function pointed(path: string, stroke: Stroke, pen: Element | undefined): readonly Instruction[] {
  const drawn = withHeads(path, stroke.width, headIn(pen, 'a:headEnd'), headIn(pen, 'a:tailEnd')), thin = { colour: stroke.colour, width: stroke.width }
  return [{ kind: 'path', path: drawn.path, stroke }, ...drawn.heads.map((h): Instruction => (h.filled ? { kind: 'path', path: h.path, fill: { kind: 'solid', colour: stroke.colour } } : { kind: 'path', path: h.path, stroke: thin }))]
}
interface Wanted { readonly series: Line | Dots; readonly spots: readonly (Spot | undefined)[]; readonly lined: boolean; readonly marked: boolean; readonly varied: boolean; readonly joined: boolean; readonly width: number }
function drawSeries({ series: s, spots, lined, marked, varied, joined, width }: Wanted, looks: LookPainter, inside: (spot: Spot) => boolean): Drawn {
  const painted = looksOf(s, varied, looks.theme), instructions: Instruction[] = [], marks: Mark[] = [], pieces: Spot[][] = [[]], styled = new Set(s.points.filter((p) => p.parts.some((e) => e.name === 'c:spPr')).map((p) => p.key))
  for (const spot of spots) { if (spot === undefined) { if (!joined) pieces.push([]) } else pieces.at(-1)?.push(spot) }
  if (lined) for (const piece of pieces) {
    const stroke = strokeOf(s.look, looks.theme, { line: painted.usual, width })
    if (piece.length < 2) continue
    if (styled.size === 0 || s.smooth) { if (stroke !== undefined) instructions.push({ kind: 'path', path: line(piece, s.smooth), stroke: { cap: 'round', join: 'round', ...stroke } }); continue }
    for (const [i, p] of piece.entries()) { const a = piece[i - 1], { look } = painted.point(p.key, p.row), own = strokeOf(look, looks.theme, { line: painted.usual, width }); if (a !== undefined && own !== undefined) instructions.push(...pointed(line([a, p], false), own, child(look, 'a:ln'))) }
  }
  for (const p of pieces.flat()) {
    const point = painted.point(p.key, p.row), symbol = symbolOf(point.marker, s.number, marked)
    if (!inside(p)) continue
    instructions.push(...symbolAt(point.marker, symbol, p, point.usual, looks))
    marks.push({ series: s.number, row: p.row, usual: 'r', place: (place) => beside(p, symbol === 'none' ? 3 : symbolSize(point.marker) / 2 + 2, place) })
  }
  return { instructions, marks }
}
const together = (all: readonly Drawn[]): Drawn => ({ instructions: all.flatMap((d) => d.instructions), marks: all.flatMap((d) => d.marks) })
const inFrame = ({ frame }: PlotSpace) => (p: Spot): boolean => p.x >= frame.x - 1 && p.x <= frame.x + frame.width + 1 && p.y >= frame.y - 1 && p.y <= frame.y + frame.height + 1

export function drawLines(group: Group, keys: readonly number[], plot: PlotSpace, side: Side, looks: LookPainter, blanks: 'gap' | 'zero' | 'joined'): Drawn {
  const { categories, scale } = side, stacks = stackOf(group, keys.length)
  if (categories === undefined) return { instructions: [], marks: [] }
  const lines = new Map(group.series.map((s) => [s.number, keys.map((key, row): Spot | undefined => {
    const v = stacks.get(s.number)?.[row]?.to ?? (blanks === 'zero' ? 0 : undefined), centre = categories.centre(row)
    return v === undefined || Number.isNaN(centre) || (scale.log && v <= 0) ? undefined : { ...at(plot, centre, scale.place(v)), row, key }
  })])), tx = themeShade('tx1', looks.theme), extra: Instruction[] = []
  for (const e of group.kept.filter((k) => k.name === 'c:hiLowLines' || k.name === 'c:dropLines')) {
    const stroke = strokeOf(child(e, 'c:spPr'), looks.theme, { line: tx })
    for (const row of keys.keys()) { const ys = [...lines.values()].flatMap((l) => l[row] ?? []), [first] = ys; if (first !== undefined && stroke !== undefined) extra.push({ kind: 'path', path: `M${first.x} ${Math.min(...ys.map((p) => p.y))}V${e.name === 'c:dropLines' ? plot.frame.y + plot.frame.height : Math.max(...ys.map((p) => p.y))}`, stroke }) }
  }
  if (group.kept.some((e) => e.name === 'c:upDownBars')) looks.note('Up and down bars are left out')
  const marked = group.kept.find((e) => e.name === 'c:marker')?.attributes['val'] === '1', drawn = together(group.series.map((s) => drawSeries({ series: s, spots: lines.get(s.number) ?? [], lined: hasLine(s.look, true), marked, varied: group.varied && group.series.length === 1, joined: blanks === 'joined', width: 2.25 }, looks, inFrame(plot))))
  return { instructions: [...extra, ...drawn.instructions], marks: drawn.marks }
}
export function drawAreas(group: Group, keys: readonly number[], plot: PlotSpace, side: Side, looks: LookPainter): Drawn {
  const { categories, scale } = side, stacks = stackOf(group, keys.length), instructions: Instruction[] = [], marks: Mark[] = []
  if (categories === undefined) return { instructions, marks }
  const rows = keys.map((_, row) => row).filter((row) => !Number.isNaN(categories.centre(row))), low = scale.log ? scale.least : Math.min(scale.most, Math.max(scale.least, 0))
  for (const s of group.stack === 'none' ? group.series : group.series.toReversed()) {
    const list = stacks.get(s.number) ?? [], top = rows.map((row) => at(plot, categories.centre(row), scale.place(Math.min(scale.most, Math.max(scale.least, list[row]?.to ?? 0))))), bottom = rows.map((row) => at(plot, categories.centre(row), scale.place(Math.min(scale.most, Math.max(scale.least, group.stack === 'none' ? low : list[row]?.from ?? low)))))
    const path = `${[...top, ...bottom.toReversed()].map((p, i) => `${i === 0 ? 'M' : 'L'}${p.x} ${p.y}`).join('')}Z`
    if (top.length > 1) instructions.push(...looks.shape(path, plot.frame, s.look, { fill: looksOf(s, false, looks.theme).usual }))
    for (const [i, row] of rows.entries()) { const a = top[i], b = bottom[i]; if (a !== undefined && b !== undefined && list[row] !== undefined) marks.push({ series: s.number, row, usual: 'ctr', place: () => ({ x: (a.x + b.x) / 2, y: (a.y + b.y) / 2, across: 'middle', down: 'middle' }) }) }
  }
  return { instructions, marks }
}
export function drawDots(series: readonly Dots[], sized: boolean, style: string, share: number, varied: boolean, plot: PlotSpace, side: Side, looks: LookPainter): Drawn {
  const { across, scale } = side
  if (across === undefined) return { instructions: [], marks: [] }
  const most = Math.max(0, ...series.flatMap((s) => (s.size?.values ?? []).map((v) => (typeof v === 'number' ? v : 0)))), widest = Math.min(plot.frame.width, plot.frame.height) * 0.25 * share
  return together(series.map((s) => {
    const spots = s.keys.map((key, row): Spot | undefined => { const x = numberAt(s.x, row) ?? (s.x.values.some((v) => typeof v === 'number') ? undefined : row + 1), y = numberAt(s.y, row); return x === undefined || y === undefined || (across.log && x <= 0) || (scale.log && y <= 0) ? undefined : { ...at(plot, across.place(x), scale.place(y)), row, key } })
    if (!sized) return drawSeries({ series: s, spots, lined: hasLine(s.look, style !== 'lineMarker' || s.look !== undefined), marked: true, varied, joined: false, width: 2.25 }, looks, inFrame(plot))
    const painted = looksOf(s, varied, looks.theme), instructions: Instruction[] = [], marks: Mark[] = []
    for (const p of spots) {
      const size = p === undefined ? undefined : numberAt(s.size, p.row)
      if (p === undefined || size === undefined || size <= 0 || most === 0 || !inFrame(plot)(p)) continue
      const r = Math.sqrt(size / most) * widest / 2, { look, usual } = painted.point(p.key, p.row)
      instructions.push(...looks.shape(circle(p.x, p.y, r), { x: p.x - r, y: p.y - r, width: 2 * r, height: 2 * r }, look, { fill: usual }))
      marks.push({ series: s.number, row: p.row, usual: 'r', place: (place) => beside(p, r, place) })
    }
    return { instructions, marks }
  }))
}

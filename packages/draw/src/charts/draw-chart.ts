import { child } from '@office/ooxml'
import type { FontBook } from '../fonts/font-book.ts'
import type { Frame, Instruction } from '../model/drawing.ts'
import { withHeads } from '../layout/arrow-heads.ts'
import { rectangle } from '../text/draw-line.ts'
import { valueOf } from './assembled.ts'
import type { Chart } from './chart.ts'
import { linesOf } from './chart.ts'
import type { ChartSpec, Group, Plot, Title } from './chart-spec.ts'
import { drawAxis, drawGrid, drawTrends } from './draw-axes.ts'
import { drawBars, type Drawn } from './draw-bars.ts'
import { LabelPainter } from './draw-data-labels.ts'
import { legendFor } from './draw-legend.ts'
import { drawAreas, drawDots, drawLines } from './draw-lines.ts'
import { drawRound } from './draw-pies.ts'
import { tableFor } from './draw-table.ts'
import { ChartWords } from './chart-words.ts'
import { labelTextsOf, nameOf, shownSeries } from './find-in-chart.ts'
import { growthArrow } from './growth-arrow.ts'
import { quiet } from './defaults.ts'
import { solid } from './looks.ts'
import { LookPainter } from './paint-looks.ts'
import { manual, manualFrame, SpacePlanner, type PlotSpace, type Side } from './plot-space.ts'
import { numberAt, shown } from './chart-scales.ts'
import { shadeOf, themeShade, type ChartTheme } from './theme-colours.ts'

export interface DrawnChart { readonly instructions: readonly Instruction[]; readonly notExact: readonly string[] }
const edge = 6
interface Pens { readonly words: ChartWords; readonly looks: LookPainter; readonly labels: LabelPainter }

function titleOf(spec: ChartSpec): Title | undefined {
  const list = shownSeries(spec), [one] = list, own = one === undefined ? 'Chart title' : nameOf(one, 0)
  if (spec.title !== undefined) return spec.title.text === '' && spec.title.rich === undefined ? { ...spec.title, text: list.length === 1 ? own : 'Chart title' } : spec.title
  return spec.titleGone || list.length !== 1 || one?.name === undefined ? undefined : { text: own, overlay: false }
}
function drawTitle(title: Title, whole: Frame, { words, looks }: Pens, sized: boolean): { readonly instructions: readonly Instruction[]; readonly below: number } {
  const base = { ...words.base, size: sized ? words.base.size * 1.2 : 18, bold: true }, style = words.style(title.words, base), written = title.rich === undefined ? words.write(title.text, style, whole.width * 0.9) : words.rich(title.rich, style, whole.width * 0.9), x = manual(title.layout, 'c:x'), y = manual(title.layout, 'c:y')
  const left = x === undefined ? whole.x + (whole.width - written.width) / 2 : whole.x + x * whole.width, top = y === undefined ? whole.y + edge : whole.y + y * whole.height, frame = { x: left - 4, y: top - 2, width: written.width + 8, height: written.height + 4 }
  return { instructions: [...(title.look === undefined ? [] : looks.shape(rectangle(frame.x, frame.y, frame.width, frame.height), frame, title.look, {})), ...words.put(written, left, top, 'start', 'start')], below: title.overlay ? 0 : top - whole.y + written.height + 6 }
}
const depths: Readonly<Record<Group['kind'], number>> = { area: 0, column: 1, bar: 1, line: 2 }
function drawGroups(spec: ChartSpec, plot: Extract<Plot, { readonly kind: 'axes' }>, space: PlotSpace, { looks }: Pens): readonly { readonly drawn: Drawn; readonly group: Group }[] {
  const order = [...plot.groups].sort((a, b) => (a.on === b.on ? depths[a.kind] - depths[b.kind] : a.on === 'first' ? -1 : 1)), { keys } = plot.rows
  return order.map((group) => {
    const side: Side = group.on === 'second' ? space.second ?? space.first : space.first
    return { group, drawn: group.kind === 'area' ? drawAreas(group, keys, space, side, looks) : group.kind === 'line' ? drawLines(group, keys, space, side, looks, spec.blanks) : drawBars(group, keys, space, side, looks) }
  })
}
function labelsFor(spec: ChartSpec, drawn: readonly Drawn[], { labels }: Pens): readonly Instruction[] {
  const { plot } = spec, list = shownSeries(spec), texts = plot.kind === 'dots' ? [] : plot.rows.keys.map((_, i) => labelTextsOf(plot.rows.labels, i)), numeric = plot.kind === 'dots' ? undefined : plot.rows.labels.kind === 'numbers' ? plot.rows.labels : undefined
  return drawn.flatMap((d) => d.marks).flatMap((m) => {
    const series = list.find((s) => s.number === m.series)
    if (series?.labels === undefined) return []
    const dots = 'keys' in series ? series : undefined, key = dots === undefined ? (plot.kind === 'dots' ? undefined : plot.rows.keys[m.row]) : dots.keys[m.row], values = 'keys' in series ? series.y : series.values
    const category = dots !== undefined ? shown(numberAt(dots.x, m.row) ?? null, dots.x.format ?? 'General', spec.from1904) : numeric === undefined ? texts[m.row] ?? '' : shown(numeric.levels[0]?.[m.row] ?? null, numeric.format ?? 'General', spec.from1904)
    const ready = key === undefined ? undefined : labels.ready({ series, name: nameOf(series, list.indexOf(series)), key, row: m.row, category, value: values, size: dots?.size, place: m.place, usual: m.usual }, series.labels)
    return ready === undefined ? [] : labels.draw(ready)
  })
}
function arrowOn(chart: Chart, whole: Frame, { words, looks }: Pens): readonly Instruction[] {
  const arrow = growthArrow(chart), shade = shadeOf(solid(quiet), looks.theme) ?? themeShade('tx1', looks.theme)
  if (arrow === undefined) return []
  const point = (p: { readonly x: number; readonly y: number }) => ({ x: whole.x + p.x * whole.width, y: whole.y + p.y * whole.height }), a = point(arrow.from), b = point(arrow.to), drawn = withHeads(`M${a.x} ${a.y}L${b.x} ${b.y}`, 1, undefined, { kind: 'triangle', width: 'med', length: 'med' })
  const text = words.write(arrow.text, { ...words.base, bold: true, colour: shade.colour })
  return [
    { kind: 'path', path: drawn.path, stroke: { colour: shade.colour, width: 1 } }, ...drawn.heads.map((h): Instruction => (h.filled ? { kind: 'path', path: h.path, fill: { kind: 'solid', colour: shade.colour } } : { kind: 'path', path: h.path, stroke: { colour: shade.colour, width: 1 } })),
    ...words.put(text, (a.x + b.x) / 2, (a.y + b.y) / 2 - Math.abs(b.y - a.y) * text.width / 2 / Math.max(1, Math.abs(b.x - a.x)) - 3, 'middle', 'end'),
  ]
}
function drawPlot(chart: Chart, whole: Frame, area: Frame, pens: Pens): readonly Instruction[] {
  const { spec } = chart, { plot, table } = spec, { words, looks, labels } = pens
  if (plot.kind === 'pie' || plot.kind === 'rings') {
    const given = manualFrame(spec.layout, whole), drawn = drawRound(plot, given ?? { x: area.x + 4, y: area.y + 4, width: Math.max(10, area.width - 8), height: Math.max(10, area.height - 8) }, given !== undefined && valueOf(child(spec.layout, 'c:manualLayout'), 'c:layoutTarget') === 'inner', looks, labels)
    return [...drawn.instructions, ...drawn.labels]
  }
  const below = table === undefined ? undefined : tableFor(spec, table, words, looks, whole.width), space = new SpacePlanner(spec, words, whole).plan(area, below?.height ?? 0, below?.aside ?? 0), { first, second, frame } = space, inside = rectangle(frame.x, frame.y, frame.width, frame.height)
  const groups = plot.kind === 'axes' ? drawGroups(spec, plot, space, pens) : [], list = plot.kind === 'dots' ? [drawDots(plot.series, plot.sized, plot.style, (plot.scale ?? 100) / 100, plot.varied && plot.series.length === 1, space, first, looks)] : groups.map((g) => g.drawn), axes = [first.x, first.y, ...(second === undefined ? [] : [second.x, second.y])]
  const trends = [...linesOf(spec).map((s) => ({ kept: s.kept, spots: plot.kind === 'axes' ? s.values.values.flatMap((v, i) => (typeof v === 'number' ? [{ x: first.categories?.centre(i) ?? 0, y: first.scale.place(v) }] : [])) : [] })), ...(plot.kind === 'dots' ? plot.series.map((s) => ({ kept: s.kept, spots: s.keys.flatMap((_, i) => { const x = numberAt(s.x, i), y = numberAt(s.y, i); return x === undefined || y === undefined ? [] : [{ x: first.across?.place(x) ?? 0, y: first.scale.place(y) }] }) })) : [])].flatMap((t) => drawTrends(t.kept, t.spots, looks, space))
  return [
    ...looks.shape(inside, frame, spec.plotLook, {}), ...axes.flatMap((a) => drawGrid(a, space, looks)), { kind: 'clip', path: rectangle(frame.x - 1, frame.y - 1, frame.width + 2, frame.height + 2), inside: [...list.flatMap((d, i) => (plot.kind === 'dots' || groups[i]?.group.kind === 'line' ? [] : d.instructions)), ...trends] },
    ...axes.flatMap((a) => drawAxis(a, space, whole, words, looks)), ...list.flatMap((d, i) => (plot.kind === 'dots' || groups[i]?.group.kind === 'line' ? d.instructions : [])), ...(below?.draw(frame, first.categories) ?? []), ...labelsFor(spec, list, pens), ...arrowOn(chart, whole, pens),
  ]
}
export function drawChart(chart: Chart, frame: Frame, fonts: FontBook, theme: ChartTheme): DrawnChart {
  const { spec } = chart, words = new ChartWords(fonts, theme, spec.words), looks = new LookPainter(theme), pens: Pens = { words, looks, labels: new LabelPainter(words, looks, frame, spec.from1904) }, out: Instruction[] = [...looks.shape(rectangle(frame.x, frame.y, frame.width, frame.height), frame, spec.look, {})]
  if (frame.width < 8 || frame.height < 8) return { instructions: out, notExact: [] }
  const title = titleOf(spec), top = title === undefined ? undefined : drawTitle(title, frame, pens, spec.words !== undefined), start = top === undefined ? edge : Math.min(top.below, frame.height * 0.5)
  let area = { x: frame.x + edge, y: frame.y + start, width: Math.max(8, frame.width - 2 * edge), height: Math.max(8, frame.height - start - edge) }
  const legend = legendFor(spec, frame, words, looks), side = spec.legend?.side, lx = manual(spec.legend?.layout, 'c:x'), ly = manual(spec.legend?.layout, 'c:y'), after: Instruction[] = []
  if (legend !== undefined) {
    const x = side === 'left' ? area.x : side === 'right' || side === 'corner' ? area.x + area.width - legend.width : frame.x + (frame.width - legend.width) / 2, y = side === 'top' || side === 'corner' ? area.y : side === 'bottom' ? area.y + area.height - legend.height : area.y + Math.max(0, (area.height - legend.height) / 2)
    after.push(...legend.draw(lx === undefined ? x : frame.x + lx * frame.width + 3, ly === undefined ? y : frame.y + ly * frame.height + 1))
    const w = Math.min(legend.width + 8, area.width * 0.6), h = Math.min(legend.height + 6, area.height * 0.6)
    if (spec.legend?.overlay !== true) area = side === 'left' ? { ...area, x: area.x + w, width: area.width - w } : side === 'right' || side === 'corner' ? { ...area, width: area.width - w } : side === 'top' ? { ...area, y: area.y + h, height: area.height - h } : { ...area, height: area.height - h }
  }
  out.push(...drawPlot(chart, frame, area, pens), ...after, ...(top?.instructions ?? []))
  if (spec.keptOutside.some((e) => e.name === 'c:userShapes') && spec.finance?.kind !== 'growth') looks.note('Drawings on top of a chart are left out')
  return { instructions: out, notExact: [...words.notes, ...looks.notes] }
}

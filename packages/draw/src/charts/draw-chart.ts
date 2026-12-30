import { scatterRanges } from './scatter-ranges.ts'
import { pointLeader } from './point-leader.ts'
import { mixedLegend } from './mixed-legend.ts'
import { innerLayout } from './defaults.ts'
import { child, element, type Element } from '@office/ooxml'
import type { FontBook } from '../fonts/font-book.ts'
import type { Frame, Instruction } from '../model/drawing.ts'
import { rectangle } from '../text/draw-line.ts'
import { valueOf } from './assembled.ts'
import type { Chart } from './chart.ts'
import { clustered, isRound, ruleOf, seriesOf } from './chart.ts'
import type { ChartSpec, Group, Plot, Title } from './chart-spec.ts'
import { chartTargets, type ChartTarget } from './chart-targets.ts'
import { drawAxis, drawGrid, type Trended } from './draw-axes.ts'
import { drawBars, type Drawn, type Mark } from './draw-bars.ts'
import { alignedLabels, LabelPainter, type ReadyLabel } from './draw-data-labels.ts'
import { legendFor } from './draw-legend.ts'
import { drawAreas, drawDots, drawLines } from './draw-lines.ts'
import { drawRound } from './draw-pies.ts'
import { drawBlocks } from './draw-blocks.ts'
import { drawRadar } from './draw-radar.ts'
import { tableFor } from './draw-table.ts'
import { ChartWords } from './chart-words.ts'
import { nameOf, shownSeries } from './find-in-chart.ts'
import { labelTextsOf, shownAt } from './formats-of-values.ts'
import { LookPainter } from './paint-looks.ts'
import { type PlotSpace, type Side } from './plot-place.ts'
import { clipped, manual, manualFrame, SpacePlanner } from './plot-space.ts'
import { blanksOf, dotAt, numberAt, type Blanks } from './chart-scales.ts'
import type { ChartTheme } from './theme-colours.ts'

export { chartTargetAt, type ChartTarget } from './chart-targets.ts'
export interface DrawnChart {
  readonly targets: readonly ChartTarget[]
  readonly instructions: readonly Instruction[]
  readonly notExact: readonly string[]
}
const widestEdge = 6,
  tightest = 12
interface Pens {
  readonly words: ChartWords
  readonly looks: LookPainter
  readonly labels: LabelPainter
}

function titleOf(spec: ChartSpec, mixed: boolean): Title | undefined {
  const list = shownSeries(spec),
    [one] = list,
    own = one === undefined ? 'Chart title' : nameOf(one, 0)
  if (spec.title !== undefined)
    return spec.title.text === '' && spec.title.rich === undefined
      ? { ...spec.title, text: !mixed && list.length === 1 ? own : 'Chart title' }
      : spec.title
  return mixed || spec.titleGone || list.length !== 1 || one?.name === undefined
    ? undefined
    : { text: own, overlay: false }
}
function drawTitle(
  title: Title,
  whole: Frame,
  { words, looks }: Pens,
  sized: boolean,
): { readonly instructions: readonly Instruction[]; readonly below: number } {
  const base = { ...words.base, size: sized ? words.base.size * 1.2 : 18, bold: true },
    style = words.style(title.words, base),
    written =
      title.rich === undefined
        ? words.write(title.text, style, whole.width * 0.9)
        : words.rich(title.rich, style, whole.width * 0.9),
    x = manual(title.layout, 'c:x'),
    y = manual(title.layout, 'c:y')
  const left = x === undefined ? whole.x + (whole.width - written.width) / 2 : whole.x + x * whole.width,
    top = y === undefined ? whole.y + widestEdge : whole.y + y * whole.height,
    frame = { x: left - 4, y: top - 2, width: written.width + 8, height: written.height + 4 }
  return {
    instructions: [
      ...(title.look === undefined
        ? []
        : looks.shape(rectangle(frame.x, frame.y, frame.width, frame.height), frame, title.look, {})),
      ...words.put(written, left, top, 'start', 'start'),
    ],
    below: title.overlay ? 0 : top - whole.y + written.height + 6,
  }
}
const depths: Readonly<Record<Group['kind'], number>> = {
  area: 0,
  column: 1,
  bar: 1,
  line: 2,
  radar: 2,
  filled_radar: 0,
  candlestick: 2,
  high_low_close: 2,
}
const sideOf = (group: Group, { first, second }: PlotSpace): Side => (group.on === 'second' ? (second ?? first) : first)
function drawGroups(
  plot: Extract<Plot, { readonly kind: 'axes' }>,
  space: PlotSpace,
  { looks }: Pens,
  blanks: Blanks,
): readonly { readonly drawn: Drawn; readonly group: Group }[] {
  const order = [...plot.groups].sort((a, b) =>
      a.on === b.on ? depths[a.kind] - depths[b.kind] : a.on === 'first' ? -1 : 1,
    ),
    { keys } = plot.rows
  return order.map((group) => {
    const side = sideOf(group, space)
    return {
      group,
      drawn:
        group.kind === 'area'
          ? drawAreas(group, space, side, looks, blanks)
          : ruleOf(group).stroked
            ? drawLines(group, keys, space, side, looks, blanks)
            : drawBars(group, keys, space, side, looks, blanks),
    }
  })
}
function labelsFor(
  spec: ChartSpec,
  drawn: readonly Drawn[],
  { labels, looks }: Pens,
  whole: Frame,
): readonly Instruction[] {
  const { plot } = spec,
    list = shownSeries(spec),
    all = new Map(seriesOf(spec).map((s) => [s.number, { series: s, name: nameOf(s, list.indexOf(s)) }])),
    texts = plot.kind === 'dots' ? [] : plot.rows.keys.map((_, i) => labelTextsOf(plot.rows.labels, i, spec.from1904))
  const units = new Map<number, number>()
  if (plot.kind === 'axes') {
    for (const group of plot.groups) {
      const size = (group.on === 'first' ? plot.first : plot.second)?.y.unit?.size
      if (size !== undefined && size > 0) for (const s of group.series) units.set(s.number, size)
    }
  }
  const ready = (m: Mark): ReadyLabel | undefined => {
    const item = all.get(m.series)
    if (item === undefined) return undefined
    const { series, name } = item
    if (series.labels === undefined) return undefined
    const dots = 'keys' in series ? series : undefined,
      key = dots === undefined ? (plot.kind === 'dots' ? undefined : plot.rows.keys[m.row]) : dots.keys[m.row],
      values = 'keys' in series ? series.y : series.values
    const category = dots !== undefined ? shownAt(dots.x, m.row, spec.from1904) : (texts[m.row] ?? '')
    return key === undefined
      ? undefined
      : labels.ready(
          {
            series,
            name,
            key,
            row: m.row,
            category,
            value: values,
            unit: plot.kind === 'dots' ? plot.first.y.unit?.size : units.get(m.series),
            blank: 0,
            size: dots?.size,
            place: m.place,
            usual: m.usual,
          },
          series.labels,
        )
  }
  const align =
    spec.alignClusterLabels === true && plot.kind === 'axes'
      ? new Set(plot.groups.filter(clustered).flatMap((g) => g.series.map((s) => s.number)))
      : undefined
  return drawn.flatMap(({ marks }) => {
    if (align === undefined || marks[0] === undefined || !align.has(marks[0].series))
      return marks.flatMap((m) => {
        const label = ready(m)
        if (label === undefined) return []
        const series = all.get(m.series)?.series
        const line =
          plot.kind === 'dots' ||
          (plot.kind === 'axes' &&
            plot.groups.some((g) => g.kind === 'line' && g.series.some((s) => s.number === m.series)))
        return line ? pointLeader(series?.labels, label, m.place('ctr'), looks, whole, labels) : labels.draw(label)
      })
    const items = marks.flatMap((m) => {
      const label = ready(m)
      return label === undefined ? [] : [{ row: m.row, label }]
    })
    return alignedLabels(items).flatMap((label) => labels.draw(label))
  })
}
interface Guides {
  readonly spec: ChartSpec
  readonly shared?: 'x' | 'y'
}
function drawPlot(
  chart: Chart,
  whole: Frame,
  area: Frame,
  pens: Pens,
  guides?: Guides,
): Pick<DrawnChart, 'instructions' | 'targets'> {
  const { spec } = chart,
    { plot, table } = spec,
    { words, looks, labels } = pens
  if (plot.kind === 'pie' || plot.kind === 'rings') {
    const given = manualFrame(spec.layout, whole),
      drawn = drawRound(
        plot,
        spec.from1904,
        given ?? {
          x: area.x + 4,
          y: area.y + 4,
          width: Math.max(10, area.width - 8),
          height: Math.max(10, area.height - 8),
        },
        given !== undefined && valueOf(child(spec.layout, 'c:manualLayout'), 'c:layoutTarget') === 'inner',
        looks,
        labels,
      )
    return { instructions: [...drawn.instructions, ...drawn.labels], targets: chartTargets(spec, [drawn], area) }
  }
  if (plot.kind === 'blocks') {
    const drawn = drawBlocks(spec, plot, area, pens)
    return { instructions: drawn.instructions, targets: chartTargets(spec, [drawn], area) }
  }
  if (plot.kind === 'axes' && isRound(plot.groups[0])) {
    const given = manualFrame(spec.layout, whole),
      inner = given !== undefined && valueOf(child(spec.layout, 'c:manualLayout'), 'c:layoutTarget') === 'inner',
      round = drawRadar(spec, plot, given ?? area, inner, words, looks, blanksOf(spec))
    return {
      instructions: [...round.instructions, ...labelsFor(spec, [round.drawn], pens, whole)],
      targets: chartTargets(spec, [round.drawn], area),
    }
  }
  const below = table === undefined ? undefined : tableFor(spec, table, words, looks, whole.width),
    joint =
      plot.kind === 'axes' && guides?.shared !== undefined && guides.spec.plot.kind === 'dots'
        ? { ...spec, plot: { ...plot, sharedPoints: { series: guides.spec.plot.series, coordinate: guides.shared } } }
        : spec,
    space = new SpacePlanner(joint, words, whole).plan(area, below?.height ?? 0, below?.aside ?? 0),
    { first, second, frame } = space,
    inside = rectangle(frame.x, frame.y, frame.width, frame.height)
  const blanks = blanksOf(spec),
    groups = plot.kind === 'axes' ? drawGroups(plot, space, pens, blanks) : [],
    axes = [first.x, first.y, ...(second === undefined ? [] : [second.x, second.y])]
  const list = plot.kind === 'dots' ? [drawDots(plot, space, first, looks, blanks)] : groups.map((g) => g.drawn),
    above = plot.kind === 'dots' ? list : groups.flatMap(({ group, drawn }) => (ruleOf(group).stroked ? [drawn] : [])),
    under = list.filter((d) => !above.includes(d))
  const overlay: Instruction[] = []
  if (guides?.spec.plot.kind === 'dots') {
    const spec = guides.spec
    const planned = new SpacePlanner({ ...spec, layout: innerLayout(0, 0, 1, 1) }, words, frame).plan(frame, 0, 0)
    const secondary =
      guides.shared === undefined
        ? planned
        : { ...planned, first: { ...planned.first, [guides.shared === 'x' ? 'across' : 'scale']: first.scale } }
    const missing = blanksOf(spec)
    const marks = drawDots(guides.spec.plot, secondary, secondary.first, looks, missing)
    const trends = trendsOf(spec.plot, secondary, missing).flatMap((t) => scatterRanges(t, looks, secondary))
    overlay.push(...clipped(frame, trends), ...marks.instructions, ...labelsFor(spec, [marks], pens, whole))
  }
  return {
    targets: chartTargets(spec, [...under, ...above], frame),
    instructions: [
      ...looks.shape(inside, frame, spec.plotLook, {}),
      ...axes.flatMap((a) => drawGrid(a, space, looks)),
      ...clipped(frame, [
        ...under.flatMap((d) => d.instructions),
        ...trendsOf(plot, space, blanks).flatMap((t) => scatterRanges(t, looks, space)),
      ]),
      ...axes.flatMap((a) => drawAxis(a, space, whole, words, looks)),
      ...(plot.kind === 'dots' && plot.sized
        ? clipped(
            whole,
            above.flatMap((d) => d.instructions),
            0,
          )
        : above.flatMap((d) => d.instructions)),
      ...overlay,
      ...(below?.draw(frame, first.categories) ?? []),
      ...labelsFor(spec, list, pens, whole),
    ],
  }
}
function trendsOf(plot: Plot, space: PlotSpace, blanks: Blanks): readonly Trended[] {
  if (plot.kind === 'pie' || plot.kind === 'rings' || plot.kind === 'blocks') return []
  if (plot.kind === 'dots') {
    const { across, scale } = space.first
    return plot.series.map((s) => ({
      kept: s.kept,
      curved: scale.log || across?.log === true,
      spots: s.keys.flatMap((_, i) => {
        const dot = dotAt(s, i, blanks)
        return typeof dot === 'string' ? [] : [{ ...dot, row: i }]
      }),
      placed: (p) =>
        across === undefined || (across.log && p.x <= 0) || (scale.log && p.y <= 0)
          ? undefined
          : { x: across.place(p.x), y: scale.place(p.y) },
    }))
  }
  return plot.groups.flatMap((g) =>
    g.series.map((s): Trended => {
      const { categories, scale } = sideOf(g, space),
        [one = 0, two = 1] = (categories?.order ?? []).slice(0, 2).map((row) => categories?.centre(row) ?? 0)
      return {
        kept: s.kept,
        curved: scale.log,
        count: (x) => (one === two ? 1 : 1 + (x - one) / (two - one)),
        spots: (categories?.order ?? []).flatMap((row) => {
          const y = numberAt(s.values, row)
          return y === undefined ? [] : [{ x: categories?.centre(row) ?? 0, y, row }]
        }),
        placed: (p) => (scale.log && p.y <= 0 ? undefined : { x: p.x, y: scale.place(p.y) }),
      }
    }),
  )
}
const inked = (name: string, shade: readonly Element[] = []): Element =>
  element('a:solidFill', {}, [element('a:schemeClr', { val: name }, [...shade])])
const unsaidOnSheets = (): Element =>
  element('c:spPr', {}, [
    inked('bg1'),
    element('a:ln', { w: 9_525 }, [inked('tx1', [element('a:tint', { val: 75_000 })])]),
  ])
export function drawChart(
  chart: Chart,
  frame: Frame,
  fonts: FontBook,
  theme: ChartTheme,
  on: 'sheet' | 'page' = 'page',
  overlay?: Pick<DrawnChart, 'instructions' | 'notExact'>,
  guides?: Guides,
): DrawnChart {
  const { spec } = chart,
    words = new ChartWords(fonts, theme, spec.words),
    looks = new LookPainter(theme),
    pens: Pens = { words, looks, labels: new LabelPainter(words, looks, frame, spec.from1904) },
    out: Instruction[] = [
      ...looks.shape(
        rectangle(frame.x, frame.y, frame.width, frame.height),
        frame,
        spec.look ?? (on === 'sheet' ? unsaidOnSheets() : undefined),
        {},
      ),
    ]
  if (frame.width < tightest || frame.height < tightest) return { instructions: out, targets: [], notExact: [] }
  const edge = Math.min(widestEdge, frame.width / 8, frame.height / 8)
  const title = titleOf(spec, guides !== undefined),
    top = title === undefined ? undefined : drawTitle(title, frame, pens, spec.words !== undefined),
    start = top === undefined ? edge : Math.min(top.below, frame.height * 0.5)
  let area = {
    x: frame.x + edge,
    y: frame.y + start,
    width: frame.width - 2 * edge,
    height: frame.height - start - edge,
  }
  const legend =
      guides === undefined ? legendFor(spec, frame, words, looks) : mixedLegend(spec, guides.spec, frame, words, looks),
    side = spec.legend?.side,
    lx = manual(spec.legend?.layout, 'c:x'),
    ly = manual(spec.legend?.layout, 'c:y'),
    after: Instruction[] = []
  if (legend !== undefined) {
    const x =
        side === 'left'
          ? area.x
          : side === 'right' || side === 'corner'
            ? area.x + area.width - legend.width
            : frame.x + (frame.width - legend.width) / 2,
      y =
        side === 'top' || side === 'corner'
          ? area.y
          : side === 'bottom'
            ? area.y + area.height - legend.height
            : area.y + Math.max(0, (area.height - legend.height) / 2)
    after.push(
      ...legend.draw(
        lx === undefined ? x : frame.x + lx * frame.width + 3,
        ly === undefined ? y : frame.y + ly * frame.height + 1,
      ),
    )
    const w = Math.min(legend.width + 8, area.width * 0.6),
      h = Math.min(legend.height + 6, area.height * 0.6)
    if (spec.legend?.overlay !== true)
      area =
        side === 'left'
          ? { ...area, x: area.x + w, width: area.width - w }
          : side === 'right' || side === 'corner'
            ? { ...area, width: area.width - w }
            : side === 'top'
              ? { ...area, y: area.y + h, height: area.height - h }
              : { ...area, height: area.height - h }
  }
  const { instructions, targets } = drawPlot(chart, frame, area, pens, guides)
  out.push(...instructions, ...after, ...(top?.instructions ?? []))
  if (spec.keptOutside.some((e) => e.name === 'c:userShapes')) {
    if (overlay === undefined) looks.note('Drawings on top of a chart are left out')
    else {
      for (const mark of overlay.instructions) out.push(mark)
      for (const note of overlay.notExact) looks.note(note)
    }
  }
  return { instructions: out, targets, notExact: [...words.notes, ...looks.notes] }
}

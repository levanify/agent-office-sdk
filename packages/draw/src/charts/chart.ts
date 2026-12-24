import { refuse, type Refusal } from '@office/core'
import { wrongNumber, type Element } from '@office/ooxml'
import { faultIn, value } from './assembled.ts'
import { orders } from './element-order.data.ts'
import { blocksFault } from './block-rules.ts'
import { kindRules, limits, type Drawn, type KindRule } from './chart-rules.data.ts'
import {
  isStock,
  roundKinds,
  stockNamed,
  type Axes,
  type Axis,
  type ChartSpec,
  type Dots,
  type Group,
  type Labels,
  type Line,
  type PointStyle,
  type Rows,
  type StockKind,
} from './chart-spec.ts'

export const chartReasons = [
  'no_numbers',
  'different_lengths',
  'kinds_cannot_mix',
  'no_first_axis',
  'bad_limits',
  'unknown_content',
  'last_series',
  'needs_data',
  'would_lose',
  'not_that_kind',
  'not_editable',
  'unconfirmed',
  'deleted',
] as const
export type Wrong = 'invalid' | Exclude<(typeof chartReasons)[number], 'not_editable' | 'unconfirmed' | 'deleted'>
class CheckedChart {
  readonly #spec: ChartSpec
  private constructor(spec: ChartSpec) {
    this.#spec = spec
  }
  get spec(): ChartSpec {
    return this.#spec
  }
  static check(spec: ChartSpec): CheckedChart | Refusal<Wrong> {
    return firstFault(spec) ?? new CheckedChart(spec)
  }
}
export type Chart = CheckedChart
export const makeChart = (spec: ChartSpec): Chart | Refusal<Wrong> => CheckedChart.check(spec)

type HasPlot = Pick<ChartSpec, 'plot'>
export const linesOf = (spec: HasPlot): readonly Line[] => {
  const { plot } = spec
  return plot.kind === 'axes'
    ? plot.groups.flatMap((g) => g.series)
    : plot.kind === 'pie'
      ? [plot.shown, ...plot.notShown]
      : plot.kind === 'rings' || plot.kind === 'blocks'
        ? plot.series
        : []
}
export const dotsOf = (spec: HasPlot): readonly Dots[] => (spec.plot.kind === 'dots' ? spec.plot.series : [])
export const seriesOf = (spec: HasPlot): readonly (Line | Dots)[] => [...linesOf(spec), ...dotsOf(spec)]
export const rowsOf = (spec: HasPlot): Rows | undefined => (spec.plot.kind === 'dots' ? undefined : spec.plot.rows)
export const clustered = (g: Group): boolean =>
  (g.kind === 'column' || g.kind === 'bar') && g.stack === 'none' && g.series.length > 1
export const drawnAs = (group: Pick<Group, 'kind' | 'stack'>): Drawn =>
  group.stack !== 'none' && (group.kind === 'column' || group.kind === 'bar') ? `stacked ${group.kind}` : group.kind
export const isRound = (group: Pick<Group, 'kind'>): boolean => roundKinds.some((kind) => kind === group.kind)
export const standAlone = (kind: Group['kind']): string | undefined =>
  kind === 'bar'
    ? 'Horizontal bars'
    : isStock(kind)
      ? 'A stock chart'
      : roundKinds.some((round) => round === kind)
        ? 'A radar chart'
        : undefined
export const stockSeries: Readonly<Record<StockKind, string>> = {
  candlestick: 'A candlestick chart has exactly four series, in this order: open, high, low and close',
  high_low_close: 'A high-low-close chart has exactly three series, in this order: high, low and close',
}
const radarStyle = (group: Group): string | undefined =>
  group.kept.find((e) => e.name === 'c:radarStyle')?.attributes['val']
export const marksPoints = (group: Group): boolean =>
  group.kind === 'radar'
    ? radarStyle(group) === 'marker'
    : isStock(group.kind) || group.kept.find((e) => e.name === 'c:marker')?.attributes['val'] === '1'
export const ruleOf = (group: Pick<Group, 'kind' | 'stack'>): KindRule => kindRules[drawnAs(group)]

const fits = (name: string, n: number | undefined): boolean =>
  n === undefined || wrongNumber(value(name, n)) === undefined
const bad = (message: string): Refusal<Wrong> => refuse('invalid', message)

function labelFault(labels: Labels | undefined, rule: KindRule, keys: ReadonlySet<number>): Refusal<Wrong> | undefined {
  if (labels === undefined) return undefined
  if (labels.place !== undefined && !rule.places.includes(labels.place))
    return bad(
      `Labels cannot stand ${labels.place.replace('_', ' ')} in this kind of chart${rule.places.length === 0 ? '' : `. They can stand: ${rule.places.join(', ')}`}`,
    )
  if (labels.format !== undefined && labels.format.code === '') return bad('A number format cannot be blank')
  if (new Set(labels.points.map((p) => p.key)).size < labels.points.length) return bad('One point has two labels')
  if (labels.points.some((p) => !keys.has(p.key))) return bad('A label belongs to a point that is not there')
  for (const p of labels.points) {
    const fault = p.gone === true || p.tint !== undefined ? undefined : faultIn('c:dLbl', p.parts)
    if (fault !== undefined) return bad(fault)
  }
  if (labels.cells !== undefined && labels.cells.texts.length > keys.size)
    return bad('There are more labels than points')
  const fault = faultIn('c:dLbls', labels.kept)
  return fault === undefined ? undefined : bad(fault)
}
function pointFault(points: readonly PointStyle[], keys: ReadonlySet<number>): Refusal<Wrong> | undefined {
  if (new Set(points.map((p) => p.key)).size < points.length) return bad('One point is styled twice')
  if (points.some((p) => !keys.has(p.key))) return bad('A style belongs to a point that is not there')
  const fault = points.map((p) => faultIn('c:dPt', p.parts)).find((f) => f !== undefined)
  return fault === undefined ? undefined : bad(fault)
}
function seriesFault(s: Line | Dots, rule: KindRule, keys: ReadonlySet<number>): Refusal<Wrong> | undefined {
  if (s.marker !== undefined && orders[rule.series]?.split(' ').includes('c:marker') !== true)
    return bad('Only lines and scatter points have markers')
  if (s.smooth && !rule.smooth) return bad('Only lines can be smooth')
  if (s.name !== undefined && s.name.from === undefined && s.name.text === '') return bad('A name cannot be blank')
  const fault = faultIn(rule.series, s.kept),
    taken = s.kept.find((k) => modelled.has(k.name))
  if (fault !== undefined || taken !== undefined) return bad(fault ?? `${taken?.name ?? ''} is stated twice`)
  return pointFault(s.points, keys) ?? labelFault(s.labels, rule, keys)
}
const modelled: ReadonlySet<string> = new Set([
  'c:idx',
  'c:order',
  'c:tx',
  'c:spPr',
  'c:marker',
  'c:dPt',
  'c:dLbls',
  'c:cat',
  'c:val',
  'c:xVal',
  'c:yVal',
  'c:bubbleSize',
  'c:smooth',
])
const inGroup: ReadonlySet<string> = new Set([
  'c:ser',
  'c:axId',
  'c:gapWidth',
  'c:overlap',
  'c:grouping',
  'c:barDir',
  'c:varyColors',
  'c:firstSliceAng',
  'c:holeSize',
  'c:scatterStyle',
  'c:bubbleScale',
])
const groupFault = (element: string, kept: readonly Element[]): Refusal<Wrong> | undefined => {
  const fault = faultIn(element, kept),
    taken = kept.find((k) => inGroup.has(k.name))
  return fault !== undefined || taken !== undefined ? bad(fault ?? `${taken?.name ?? ''} is stated twice`) : undefined
}

function axisFault(axis: Axis, where: string): Refusal<Wrong> | undefined {
  const { least, most, log } = axis
  if (least !== undefined && most !== undefined && least >= most)
    return refuse('bad_limits', `On the ${where}, the smallest value has to be below the largest`)
  if (log !== undefined && !fits('c:logBase', log))
    return refuse('bad_limits', 'The base of a log scale is between 2 and 1,000')
  if (log !== undefined && ((least !== undefined && least <= 0) || (most !== undefined && most <= 0)))
    return refuse('bad_limits', 'On a log scale, both limits have to be above zero')
  if ((axis.every !== undefined && axis.every <= 0) || (axis.minorEvery !== undefined && axis.minorEvery <= 0))
    return refuse('bad_limits', 'The step of an axis has to be above zero')
  if (axis.format !== undefined && axis.format.code === '') return bad('A number format cannot be blank')
  if (axis.unit !== undefined && axis.unit.size <= 0) return bad('The unit of an axis has to be above zero')
  if (axis.kind !== 'numbers' && (log !== undefined || axis.unit !== undefined))
    return bad('Only an axis with numbers has a log scale or a unit')
  const fault = faultIn(axis.kind === 'labels' ? 'c:catAx' : axis.kind === 'dates' ? 'c:dateAx' : 'c:valAx', axis.kept)
  return fault === undefined ? titleFault(axis.title?.text) : bad(fault)
}
const titleFault = (text: string | undefined): Refusal<Wrong> | undefined =>
  text === undefined || text.length <= 32_000 ? undefined : bad('A title is too long')
const axesFault = (axes: Axes | undefined, category: boolean, where: string): Refusal<Wrong> | undefined =>
  axes === undefined
    ? undefined
    : axes.y.kind !== 'numbers' || (axes.x.kind === 'numbers') === category
      ? bad('An axis is of the wrong kind for this chart')
      : (axisFault(axes.x, `${where} axis of labels`) ?? axisFault(axes.y, `${where} axis of numbers`))

function lineFault(s: Line, rule: KindRule, rows: Rows, keys: ReadonlySet<number>): Refusal<Wrong> | undefined {
  if (s.values.values.length > rows.keys.length)
    return refuse('different_lengths', 'A series has more points than the chart has rows')
  return seriesFault(s, rule, keys)
}
function plotFault(spec: ChartSpec): Refusal<Wrong> | undefined {
  const { plot } = spec
  if (plot.kind === 'dots') {
    const rule = plot.sized ? kindRules.bubble : kindRules.dots
    for (const s of plot.series) {
      const n = s.keys.length,
        keys = new Set(s.keys)
      if (s.x.values.length > n || s.y.values.length > n || (s.size?.values.length ?? 0) > n || keys.size < n)
        return refuse('different_lengths', 'Each point needs its own x and y')
      if (plot.sized !== (s.size !== undefined))
        return bad('In a bubble chart every series has sizes, and in a scatter chart none has')
      const fault = seriesFault(s, rule, keys)
      if (fault !== undefined) return fault
    }
    if (!fits('c:bubbleScale', plot.scale)) return bad('The size of bubbles is a whole number between 0 and 300%')
    return axesFault(plot.first, false, 'first') ?? groupFault(rule.element, plot.kept)
  }
  const { rows } = plot,
    keys = new Set(rows.keys)
  if (keys.size < rows.keys.length) return bad('Two rows have the same key')
  if (rows.keys.some((k) => !Number.isInteger(k) || k < 0)) return bad('A row has a key that cannot be')
  if (rows.labels.levels.some((level) => level.length > rows.keys.length))
    return refuse('different_lengths', 'There are more labels than rows')
  if (plot.kind === 'blocks') {
    const rule = kindRules[plot.drawn]
    return (
      blocksFault(spec, plot, rule) ??
      plot.series.map((s) => lineFault(s, rule, rows, keys)).find((fault) => fault !== undefined)
    )
  }
  if (plot.kind !== 'axes') {
    const rule = plot.kind === 'pie' ? kindRules.pie : kindRules.rings
    if (
      !fits('c:firstSliceAng', plot.turned) ||
      (plot.kind === 'rings' && plot.hole !== 0 && !fits('c:holeSize', plot.hole))
    )
      return bad('The turn is a whole number between 0 and 360 degrees, and the hole one between 0 and 90%')
    for (const s of linesOf(spec)) {
      const fault = lineFault(s, rule, rows, keys)
      if (fault !== undefined) return fault
    }
    return groupFault(rule.element, plot.kept)
  }
  if (!plot.groups.some((g) => g.on === 'first'))
    return refuse('no_first_axis', 'Something has to stay on the first axis')
  if (plot.groups.some((g) => g.on === 'second') !== (plot.second !== undefined))
    return bad('A second axis is there only when a series uses it')
  for (const g of plot.groups) {
    const alone = standAlone(g.kind)
    if (alone !== undefined && plot.groups.some((other) => other.kind !== g.kind))
      return refuse('kinds_cannot_mix', `${alone} cannot share a chart with another kind`)
    const stock = stockNamed(g.kind)
    if (stock !== undefined) {
      const has = (name: string): boolean => g.kept.some((e) => e.name === name)
      if (plot.groups.length > 1 || g.on !== 'first' || g.stack !== 'none')
        return refuse('kinds_cannot_mix', 'A stock chart has only one axis of numbers, and no stacks')
      if (g.series.length !== (g.kind === 'candlestick' ? 4 : 3)) return bad(stockSeries[stock])
      if (!has('c:hiLowLines') || has('c:upDownBars') !== (g.kind === 'candlestick'))
        return bad('The parts of a stock chart do not fit its kind')
    }
    if (!isRound(g)) continue
    if (plot.groups.length > 1) return refuse('kinds_cannot_mix', 'A radar chart has only one axis of numbers')
    if (g.stack !== 'none' || plot.first.x.kind !== 'labels' || spec.table !== undefined)
      return bad('A radar chart has labels around it, and neither stacks nor a table of its data')
    if (radarStyle(g) === undefined || (radarStyle(g) === 'filled') !== (g.kind === 'filled_radar'))
      return bad('The style of a radar chart does not fit its kind')
  }
  for (const g of plot.groups) {
    const rule = ruleOf(g)
    if (!fits('c:gapWidth', g.gap) || !fits('c:overlap', g.overlap))
      return bad('The gap is a whole number between 0 and 500%, and the overlap one between -100 and 100%')
    if (g.kind !== 'column' && g.kind !== 'bar' && (g.gap !== undefined || g.overlap !== undefined))
      return bad('Only columns and bars have a gap and an overlap')
    const fault =
      groupFault(rule.element, g.kept) ??
      g.series.map((s) => lineFault(s, rule, rows, keys)).find((f) => f !== undefined)
    if (fault !== undefined) return fault
  }
  return axesFault(plot.first, true, 'first') ?? axesFault(plot.second, true, 'second')
}

function firstFault(spec: ChartSpec): Refusal<Wrong> | undefined {
  if (spec.pareto !== undefined) {
    const plot = spec.plot,
      groups = plot.kind === 'axes' ? plot.groups : [],
      [bars, lines] = groups
    if (
      groups.length !== 2 ||
      bars.kind !== 'column' ||
      bars.on !== 'first' ||
      bars.series.length !== 1 ||
      lines?.kind !== 'line' ||
      lines.on !== 'second' ||
      lines.series.length !== (spec.pareto.threshold === undefined ? 1 : 2)
    )
      return bad('Keep the Pareto category and cumulative series on their respective axes')
  }
  const all = seriesOf(spec),
    numbers = new Set(all.map((s) => s.number))
  if (all.length > limits.series) return bad(`Excel allows ${limits.series} series in a chart`)
  if (numbers.size < all.length) return bad('Two series have the same number')
  if (all.some((s) => Number.isInteger(s.number) && !fits('c:idx', s.number)))
    return bad('This chart has no number left for one more series. Make a new chart with these numbers')
  if (all.some((s) => !Number.isInteger(s.number) || s.number < 0 || s.number >= spec.nextSeries))
    return bad('A series has a number that this chart never gave out')
  if ((rowsOf(spec)?.keys.length ?? 0) > limits.points) return bad('There are too many points')
  if (spec.legend?.leftOut.some((n) => !numbers.has(n)) === true)
    return bad('The legend leaves out a series that is not there')
  const legend = spec.legend === undefined ? undefined : faultIn('c:legend', spec.legend.kept)
  const outside = legend ?? faultIn('c:chartSpace', spec.keptOutside) ?? faultIn('c:chart', spec.keptInside)
  if (
    spec.source.kind === 'placed' &&
    rowsOf(spec)?.labels.kind === 'levels' &&
    rowsOf(spec)?.labels.from === undefined
  )
    return bad(
      'In a spreadsheet, labels on more than one level come from cells that are next to each other. Give the whole table as "range"',
    )
  return outside === undefined ? (titleFault(spec.title?.text) ?? plotFault(spec)) : bad(outside)
}

import { isRefusal, refuse, some, type Refusal } from '@office/core'
import { element, type Element } from '@office/ooxml'
import { drawnAs, rowsOf, seriesOf, type Chart, type Wrong } from './chart.ts'
import { stockNamed } from './chart-spec.ts'
import { kindData, type ChartKind } from './chart-kinds.data.ts'
import type { Axes, ChartSpec, Finance, GroupKind, Line, Plot, Rows, Source, Stack } from './chart-spec.ts'
import {
  chartTitle,
  chartWords,
  dotAxes,
  innerLayout,
  legendAt,
  noMarker,
  niceFormat,
  plainLabels,
  radarAxes,
  secondAxes,
  seriesLook,
  stockAxes,
  usualAxes,
  withNiceFormat,
  type House,
} from './defaults.ts'
import { blockKindOf, numbersFault } from './block-rules.ts'
import { newBlocks, usualBlockLabels } from './new-blocks.ts'
import { bridge, countFrom, footballField, totalLine, type Counter, type FinanceParts } from './finance-chart.ts'
import { gaugeLegend, gaugeRings } from './gauge.ts'
import { dialStart, gaugeGiven, hasBands } from './gauge-values.ts'
import { newArrow } from './growth-arrow.ts'
import { settled } from './derived.ts'
import { inStockOrder, stockFault } from './stock.ts'
import { fromZero, withPlot } from './from-zero.ts'
import { withFill, withLine, words } from './looks.ts'
import { checkedData, isNumber, type NewData, type NewTable } from './new-data.ts'
import { newGroup, newLine, newDots, endNames } from './new-series.ts'

export interface NewChart {
  readonly kind: ChartKind
  readonly data: NewData
  readonly title?: string | undefined
  readonly totals?: readonly number[] | undefined
  readonly source: Source
  readonly keptOutside?: readonly Element[]
}

export const plainKinds: Readonly<Partial<Record<ChartKind, readonly [GroupKind, Stack]>>> = {
  column: ['column', 'none'],
  stacked_column: ['column', 'stacked'],
  percent_column: ['column', 'percent'],
  bar: ['bar', 'none'],
  stacked_bar: ['bar', 'stacked'],
  percent_bar: ['bar', 'percent'],
  line: ['line', 'none'],
  area: ['area', 'none'],
  stacked_area: ['area', 'stacked'],
  percent_area: ['area', 'percent'],
  stacked_with_totals: ['column', 'stacked'],
  growth_line: ['line', 'none'],
  radar: ['radar', 'none'],
  filled_radar: ['filled_radar', 'none'],
  candlestick: ['candlestick', 'none'],
  high_low_close: ['high_low_close', 'none'],
  combo: ['column', 'none'],
}
interface Made {
  readonly plot: Plot
  readonly finance?: Finance | undefined
  readonly hidden?: readonly number[]
  readonly layout?: Element | undefined
  readonly legend: 'none' | 'bottom' | 'bands'
}
const bare = (axes: Axes): Axes => ({ x: axes.x, y: { ...axes.y, hidden: true, grid: undefined } })
const direct = (count: number, rows: number): boolean =>
  (count === 1 && rows <= 14) || (count <= 3 && count * rows <= 18)

function tablePlot(
  kind: ChartKind,
  data: NewTable,
  house: House,
  counter: Counter,
  titled: boolean,
): Made | Refusal<Wrong> {
  const count = data.series[0]?.values.values.length ?? 0,
    rows: Rows = { keys: data.keys ?? Array.from({ length: count }, (_, i) => i), labels: data.labels },
    size = house.size - 1
  const [group, stack] = plainKinds[kind] ?? ['column', 'none'],
    drawn = drawnAs({ kind: group, stack }),
    flat = group === 'bar'
  const block = blockKindOf(kind)
  if (block !== undefined) {
    const lines = some(data.series.map((s) => newLine(s, counter.take(), block, usualBlockLabels(block, size))))
    if (lines === undefined) return refuse('no_numbers', 'A chart needs at least one series')
    const plot = newBlocks(block, rows, lines)
    return numbersFault({ plot }) ?? { legend: 'none', plot }
  }
  if (kind === 'pie' || kind === 'doughnut') {
    const round = kind === 'pie' ? 'pie' : 'rings',
      labels =
        kind === 'pie'
          ? plainLabels('outside_end', {
              shows: ['category', 'percent'],
              separator: '\n',
              format: { code: '0%', linked: false },
              words: words({ size }),
            })
          : plainLabels(undefined, {
              shows: ['percent'],
              format: { code: '0%', linked: false },
              words: words({ size, bold: true, colour: { theme: 'light1' } }),
            })
    const lines = some(data.series.map((s) => newLine(s, counter.take(), round, labels)))
    if (lines === undefined) return refuse('no_numbers', 'A chart needs at least one series')
    if (lines[0].values.values.some((v) => typeof v === 'number' && v < 0))
      return refuse('invalid', 'A pie cannot show a value below zero')
    const [shown, ...notShown] = lines
    return {
      legend: kind === 'pie' ? 'none' : 'bottom',
      plot:
        kind === 'pie'
          ? { kind: 'pie', rows, shown, notShown, turned: 0, varied: true, kept: [] }
          : { kind: 'rings', rows, series: lines, hole: 60, turned: 0, varied: true, kept: [] },
    }
  }
  const labelled =
    kind !== 'combo' &&
    (group === 'column' || group === 'bar') &&
    (stack === 'none' ? direct(data.series.length, count) : data.series.length * count <= 40)
  const labels = labelled
    ? plainLabels(stack === 'none' ? 'outside_end' : 'centre', {
        words: words({ size, colour: stack === 'none' ? { theme: 'dark1', lighter: 0.35 } : { theme: 'light1' } }),
      })
    : undefined
  const lines = some(
    data.series.map((s) => {
      const nice = (s.values.format ?? 'General') === 'General' ? niceFormat(s.values.values) : 'General',
        own = labels === undefined || nice === 'General' ? labels : { ...labels, format: { code: nice, linked: false } }
      return newLine(s, counter.take(), drawn, own)
    }),
  )
  if (lines === undefined) return refuse('no_numbers', 'A chart needs at least one series')
  const stock = stockNamed(group)
  if (stock !== undefined) {
    const own = inStockOrder(stock, lines)
    if (isRefusal(own)) return own
    const fault = stockFault(stock, data.labels, own, house.from1904 ?? false)
    if (fault !== undefined) return fault
    return {
      legend: 'none',
      plot: {
        kind: 'axes',
        rows,
        groups: [newGroup(group, 'none', 'first', own)],
        first: stockAxes(data.labels, own[0].values.format),
      },
    }
  }
  if (group === 'radar' || group === 'filled_radar')
    return {
      legend: lines.length > 1 ? 'bottom' : 'none',
      plot: {
        kind: 'axes',
        rows,
        groups: [newGroup(group, 'none', 'first', lines)],
        first: radarAxes(data.labels, lines[0].values.format),
      },
    }
  const usual = usualAxes(data.labels, lines[0].values.format, flat, true),
    percent = stack === 'percent' ? { ...usual, y: { ...usual.y, format: { code: '0%', linked: false } } } : usual
  const axes: Axes = flat ? { x: { ...percent.x, backwards: true }, y: { ...percent.y, crosses: 'most' } } : percent,
    shownAxes = labelled && stack !== 'percent' ? bare(axes) : axes
  const many = lines.length > 1 ? 'bottom' : 'none',
    second = lines.at(-1)
  if (kind === 'combo') {
    const [first, ...rest] = lines,
      columns = rest.slice(0, -1)
    if (second === undefined || rest.length === 0)
      return refuse('invalid', 'A combo needs at least two series. The last one becomes the line')
    const asLine: Line = { ...second, look: seriesLook('line', second.number), marker: noMarker(), kept: [] }
    return {
      legend: 'bottom',
      plot: {
        kind: 'axes',
        rows,
        groups: [
          newGroup('column', 'none', 'first', [first, ...columns]),
          newGroup('line', 'none', 'second', [asLine]),
        ],
        first: axes,
        second: secondAxes(axes, second.values.format),
      },
    }
  }
  if (kind === 'stacked_with_totals') {
    const total = totalLine(lines, count, counter.take(), size, [])
    return {
      legend: many,
      hidden: [total.number],
      finance: { kind: 'stacked_totals', total: total.number },
      plot: {
        kind: 'axes',
        rows,
        groups: [newGroup('column', 'stacked', 'first', lines), newGroup('line', 'none', 'first', [total])],
        first: bare(axes),
      },
    }
  }
  const named = kind === 'line' ? endNames(lines, rows, size) : undefined
  return {
    legend: named === undefined ? many : 'none',
    layout: named === undefined ? undefined : innerLayout(0.1, titled ? 0.16 : 0.05, 0.72, titled ? 0.7 : 0.81),
    plot: { kind: 'axes', rows, groups: [newGroup(group, stack, 'first', named ?? lines)], first: shownAxes },
  }
}
function financePlot(
  kind: 'bridge' | 'football_field',
  data: NewTable,
  totals: readonly number[] | undefined,
  house: House,
  counter: Counter,
): Made | Refusal<Wrong> {
  const [first, second, third] = data.series,
    count = first?.values.values.length ?? 0,
    keys = data.keys ?? Array.from({ length: count }, (_, i) => i),
    rows: Rows = { keys, labels: data.labels },
    none = { lines: [], groups: [] },
    size = house.size - 1
  if (first === undefined) return refuse('no_numbers', 'A chart needs at least one series')
  if (kind === 'bridge') {
    if (data.series.length > 1)
      return refuse('invalid', 'A bridge takes one series: the first total, then each change, then the last total')
    const at = totals ?? (count > 1 ? [0, count - 1] : [0]),
      steps = withNiceFormat(first.values)
    if (at.some((i) => i < 0 || i >= count)) return refuse('invalid', 'One of the totals is not a row of the data')
    const made = bridge(
      steps,
      at.map((i) => keys[i] ?? 0),
      keys,
      size,
      counter,
      none,
    )
    return axed(made, rows, bare(usualAxes(data.labels, steps.format, false, false)))
  }
  if (second === undefined || data.series.length > 3)
    return refuse('invalid', 'A football field takes two or three series: low, then middle if there is one, then high')
  const low = withNiceFormat(first.values),
    high = withNiceFormat((third ?? second).values),
    made = footballField(
      low,
      high,
      third === undefined ? undefined : withNiceFormat(second.values),
      size,
      counter,
      none,
    )
  if (isRefusal(made)) return made
  const axes = usualAxes(data.labels, high.format, true, true)
  return axed(made, rows, { x: { ...axes.x, backwards: true }, y: { ...axes.y, crosses: 'most' } })
}
function gaugePlot(data: NewTable, house: House, counter: Counter): Made | Refusal<Wrong> {
  const [first] = data.series,
    fault = gaugeGiven(data.series)
  if (fault !== undefined) return fault
  if (first === undefined) return refuse('no_numbers', 'A chart needs at least one series')
  const keys = data.keys ?? first.values.values.map((_, i) => i),
    rows: Rows = { keys, labels: data.labels },
    made = gaugeRings(withNiceFormat(first.values), rows, house.size - 1, counter, { lines: [], keys: [] })
  return {
    legend: hasBands(keys.length) ? 'bands' : 'none',
    finance: made.finance,
    plot: { kind: 'rings', rows, series: made.series, hole: 25, turned: dialStart, varied: true, kept: [] },
  }
}
const axed = (made: FinanceParts, rows: Rows, first: Axes): Made => ({
  legend: 'none',
  finance: made.finance,
  hidden: made.hidden,
  plot: { kind: 'axes', rows, groups: made.groups, first },
})

export function newChart(wanted: NewChart, house: House): Chart | Refusal<Wrong> {
  const data = checkedData(wanted.data),
    counter = countFrom(0),
    title = wanted.title?.trim()
  if (isRefusal(data)) return data
  const dotted = kindData[wanted.kind] === 'points' || kindData[wanted.kind] === 'sized_points'
  if (dotted !== (data.kind === 'dots'))
    return refuse(
      'invalid',
      dotted ? 'This kind needs x and y for each series' : 'This kind needs labels and values, not x and y',
    )
  let made: Made | Refusal<Wrong> | undefined
  if (data.kind === 'dots') {
    const sized = wanted.kind === 'bubble',
      series = some(data.series.map((s) => newDots(s, counter.take(), sized, house.size - 1)))
    if (series === undefined || series.some((s) => sized !== (s.size !== undefined)))
      return refuse(
        'invalid',
        sized ? 'A bubble chart needs a size for each point' : 'A scatter chart has no sizes. Ask for a bubble chart',
      )
    made = {
      legend: series.length > 1 ? 'bottom' : 'none',
      plot: {
        kind: 'dots',
        sized,
        style: 'lineMarker',
        series,
        first: dotAxes(series[0].x.format, series[0].y.format),
        varied: false,
        scale: sized ? 60 : undefined,
        kept: sized ? [element('c:showNegBubbles', { val: 0 })] : [],
      },
    }
  } else
    made =
      wanted.kind === 'bridge' || wanted.kind === 'football_field'
        ? financePlot(wanted.kind, data, wanted.totals, house, counter)
        : wanted.kind === 'gauge'
          ? gaugePlot(data, house, counter)
          : tablePlot(wanted.kind, data, house, counter, title !== undefined)
  if (isRefusal(made)) return made
  if (wanted.kind === 'growth_line') made = withArrow(made, newArrow(counter.take(), house.size - 1))
  if (made === undefined) return refuse('invalid', 'A growth arrow needs two numbers above zero to start and to end at')
  const { finance } = made,
    numbers = seriesOf(made).map((s) => s.number),
    hidden = new Set(made.hidden ?? []),
    legend = {
      ...legendAt('bottom'),
      leftOut: numbers.filter((n) => hidden.has(n)),
      words: words({ size: house.size - 1 }),
    }
  const spec: ChartSpec = {
    plot: made.plot,
    title: title === undefined || title === '' ? undefined : chartTitle(title, house),
    titleGone: title === undefined || title === '',
    layout: made.layout,
    finance,
    legend:
      made.legend === 'none'
        ? undefined
        : made.legend === 'bands'
          ? gaugeLegend(legend, rowsOf(made)?.keys.length ?? 0)
          : legend,
    look: house.background
      ? withLine(withFill(undefined, { theme: 'light1' }), { colour: 'none' })
      : withLine(withFill(undefined, 'none'), { colour: 'none' }),
    words: chartWords(house),
    blanks: 'gap',
    onlyVisible: true,
    from1904: house.from1904 ?? false,
    source: wanted.source,
    straights: [],
    nextSeries: counter.next(),
    nextRow: nextRow(made.plot),
    keptOutside: wanted.keptOutside ?? [],
    keptInside: [],
    keptInPlot: [],
    prefixes: [],
  }
  return wanted.kind === 'football_field' ? settled(spec) : withPlot(settled(spec), (plot) => fromZero(plot))
}
const nextRow = (plot: Plot): number =>
  plot.kind === 'dots'
    ? plot.series.reduce((most, s) => s.keys.reduce((m, k) => Math.max(m, k + 1), most), 0)
    : plot.rows.keys.reduce((most, k) => Math.max(most, k + 1), 0)
function withArrow(made: Made, arrow: Line): Made | undefined {
  const { plot } = made
  if (plot.kind !== 'axes') return undefined
  const [first, ...rest] = plot.groups,
    [line] = first.series,
    { values } = line.values,
    from = values.findIndex(isNumber),
    to = values.findLastIndex(isNumber),
    start = values[from],
    end = values[to],
    { keys } = plot.rows
  if (from === to || typeof start !== 'number' || typeof end !== 'number' || start <= 0 || end <= 0) return undefined
  return {
    ...made,
    hidden: [arrow.number],
    finance: {
      kind: 'growth',
      arrow: arrow.number,
      series: line.number,
      fromRow: keys[from] ?? 0,
      toRow: keys[to] ?? 0,
    },
    plot: { ...plot, groups: [{ ...first, series: [...first.series, arrow] }, ...rest] },
  }
}

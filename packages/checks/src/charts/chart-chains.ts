import {
  addChart,
  addSeries,
  ChartColour,
  type ChartKind,
  chartKinds,
  copyChart,
  moveSeries,
  nameOf,
  openChart,
  plainChartKinds,
  removeSeries,
  setAxis,
  setChartData,
  setChartStyle,
  setChartText,
  setFinanceParts,
  setSeries,
  shownSeries,
  stockKinds,
  type ChartFiles,
} from '@office/draw'
import { Schema } from 'effect'
import type { InputOf } from '@office/core'
import type { Choices } from './choices.ts'

type Data = InputOf<typeof addChart>['data']
type Cell = string | number | null
export type CellsOf = (rows: readonly (readonly Cell[])[]) => string
const words = ['Cloud', 'Devices', 'Services', 'Other & more', 'Ünits <b>', '2024', 'Net "new"'] as const
const labels = (c: Choices, count: number): string[] =>
  Array.from({ length: count }, (_, i) => (c.chance(0.9) ? `${c.one(words)} ${i + 1}` : ''))
const colour = (c: Choices): typeof ChartColour.Type =>
  Schema.decodeUnknownSync(ChartColour)(
    c.one([
      { theme: c.one(['accent1', 'accent3', 'dark2']), ...(c.chance(0.4) ? { lighter: c.one([0.2, 0.6]) } : {}) },
      c.one(['#1F3864', '#C00000']),
    ]),
  )
function stockData(c: Choices, kind: 'candlestick' | 'high_low_close', count: number): Data {
  const days = Array.from({ length: count }, () => {
      const low = c.whole(1, 400) / c.one([1, 8]),
        high = low + c.whole(0, 40),
        inside = (): number => c.whole(0, high - low) + low
      return { open: inside(), high, low, close: inside() }
    }),
    prices = (role: 'open' | 'high' | 'low' | 'close'): (number | null)[] =>
      days.map((day, i) => (i > 0 && c.chance(0.06) ? null : day[role])),
    dates = Array.from({ length: count }, (_, i) => 45_292 + i),
    dated = c.chance(0.5),
    series = [
      ...(kind === 'candlestick' ? [{ name: 'Open', values: prices('open') }] : []),
      { name: 'High', values: prices('high') },
      { name: 'Low', values: prices('low') },
      { name: 'Close', values: prices('close') },
    ]
  return {
    labels: dated ? (c.chance(0.3) ? dates.toReversed() : dates) : labels(c, count),
    labelFormat: dated ? 'd mmm yy' : undefined,
    series: c.chance(0.3) ? series.toReversed() : series,
  }
}
function blockData(c: Choices, kind: 'funnel' | 'treemap' | 'sunburst', count: number): Data {
  const levels = kind === 'funnel' ? c.maybe(() => 1, 0.1) : c.maybe(() => c.whole(1, 2), 0.7),
    values = Array.from({ length: count }, () =>
      c.chance(0.1) ? null : c.chance(0.1) ? 0 : c.whole(1, 4_000) / c.one([1, 8]),
    )
  return {
    labels: labels(c, count),
    outerLabels:
      levels === undefined
        ? undefined
        : Array.from({ length: levels }, (_, level) =>
            Array.from({ length: count }, (__, i) => (i % (2 * (levels - level)) === 0 ? `Group ${level} ${i}` : null)),
          ),
    series: [{ name: c.maybe(() => c.one(words), 0.9), values: [c.whole(1, 90), ...values.slice(1)] }],
  }
}
export function dataFor(c: Choices, kind: ChartKind | undefined, count = c.whole(2, 7)): Data {
  if (kind === 'scatter' || kind === 'bubble')
    return {
      points: Array.from({ length: c.whole(1, 3) }, (_, i) => ({
        name: `${c.one(words)} ${i}`,
        x: c.numbers(count),
        y: c.numbers(count),
        size: kind === 'bubble' ? Array.from({ length: count }, () => c.whole(1, 50)) : undefined,
        texts: c.maybe(() => labels(c, count)),
      })),
    }
  if (kind === 'football_field')
    return {
      labels: labels(c, count),
      series: [
        { name: 'Low', values: Array.from({ length: count }, () => c.whole(1, 30)) },
        ...(c.chance(0.5) ? [{ name: 'Middle', values: Array.from({ length: count }, () => c.whole(31, 40)) }] : []),
        { name: 'High', values: Array.from({ length: count }, () => c.whole(41, 90)) },
      ],
    }
  if (kind === 'bridge') return { labels: labels(c, count), series: [{ name: 'Step', values: c.numbers(count) }] }
  if (kind === 'gauge') {
    const bands = c.whole(1, 5),
      starts = c.whole(-50, 20),
      values = [
        c.whole(-80, 200),
        ...Array.from({ length: bands + 1 }, (_, i) => starts + i * c.one([10, 10.5, 20]) + i * i * 11),
      ]
    return { labels: labels(c, values.length), series: [{ name: 'Score', values }] }
  }
  if (kind === 'candlestick' || kind === 'high_low_close') return stockData(c, kind, count)
  if (kind === 'funnel' || kind === 'treemap' || kind === 'sunburst') return blockData(c, kind, count)
  const dated = c.chance(0.15),
    levels = c.chance(0.15)
  return {
    labels: dated ? Array.from({ length: count }, (_, i) => 45_292 + i * 31) : labels(c, count),
    labelFormat: dated ? 'mmm yy' : undefined,
    outerLabels:
      levels && !dated ? [Array.from({ length: count }, (_, i) => (i % 2 === 0 ? `Year ${i}` : null))] : undefined,
    series: Array.from({ length: c.whole(1, 4) }, (_, i) => ({
      name: c.chance(0.95) ? `${c.one(words)} ${i}` : undefined,
      values: c.numbers(count),
      format: c.maybe(() => c.one(['0.0%', '#,##0', '#,##0.00;(#,##0.00)']), 0.3),
    })),
  }
}
const text = (c: Choices) => c.one(['Revenue & costs', 'A "quoted" <title>', '  spaces  ', 'Größe 漢字'])
const labelLook = (c: Choices) => ({
  shows: c.maybe(() => [c.one(['value', 'category', 'series', 'percent'])]),
  place: c.maybe(() =>
    c.one(['above', 'below', 'centre', 'inside_end', 'outside_end', 'right', 'best', 'inside_base']),
  ),
  format: c.maybe(() => c.one(['0.0', '#,##0%', null])),
  separator: c.maybe(() => ', '),
  words: c.maybe(() => ({ size: c.whole(6, 20), bold: c.maybe(() => true), colour: c.maybe(() => colour(c)) })),
})
const grid = (c: Choices) => c.one(['none', 'quiet', { theme: 'accent2' }] as const)

export interface Step {
  readonly edit: { readonly name: string; readonly prepare: typeof addChart.prepare }
  readonly input: unknown
}
type Given = NonNullable<Data['labels']>
export function inCells(c: Choices, data: Data, cells: CellsOf | undefined): Data {
  if (cells === undefined) return data
  const placed = (given: Given): Given =>
      typeof given === 'string' || c.chance(0.1) ? given : cells(given.map((v) => [v])),
    some = (given: Given | undefined): Given | undefined => (given === undefined ? undefined : placed(given)),
    named = (name: string | undefined): string | undefined =>
      name === undefined || c.chance(0.2) ? name : `=${cells([[name]]).split(':')[0] ?? ''}`
  const { series, labels: inner } = data,
    outer = data.outerLabels ?? []
  if (series !== undefined && Array.isArray(inner) && (outer.length > 0 || c.chance(0.4))) {
    const levels = [...outer, inner],
      column = (given: Given, r: number): Cell => (typeof given === 'string' ? null : (given[r] ?? null))
    return {
      range: cells([
        [...levels.map(() => null), ...series.map((s, i) => s.name ?? `Series ${i + 1}`)],
        ...inner.map((_, r) => [...levels.map((l) => column(l, r)), ...series.map((s) => column(s.values, r))]),
      ]),
    }
  }
  return {
    ...data,
    labels: some(data.labels),
    outerLabels: data.outerLabels?.map(placed),
    series: data.series?.map((s) => ({ ...s, name: named(s.name), values: placed(s.values) })),
    points: data.points?.map((p) => ({
      ...p,
      name: named(p.name),
      x: placed(p.x),
      y: placed(p.y),
      size: some(p.size),
      texts: some(p.texts),
    })),
  }
}
export const firstStep = (c: Choices, kind: ChartKind, on: string, cells: CellsOf | undefined): Step => ({
  edit: addChart,
  input: { on, kind, data: inCells(c, dataFor(c, kind), cells), title: c.maybe(() => text(c), 0.7) } satisfies InputOf<
    typeof addChart
  >,
})
export const kindsInTurn = (i: number): ChartKind => chartKinds[i % chartKinds.length] ?? 'column'
export function nextStep(
  c: Choices,
  files: ChartFiles | undefined,
  chart: string,
  on: string,
  cells: CellsOf | undefined,
): Step {
  const opened = files === undefined ? undefined : openChart(files)
  if (opened === undefined || opened.kind === 'kept')
    throw new Error(opened === undefined ? 'The chart is gone' : opened.why)
  const { spec } = opened.chart,
    shown = shownSeries(spec),
    count = spec.plot.kind === 'dots' ? 4 : spec.plot.rows.keys.length,
    pick = (): string | number => {
      const i = c.whole(0, shown.length - 1),
        s = shown[i]
      return s === undefined || c.chance(0.5) ? i + 1 : nameOf(s, i)
    }
  const point = (): number => c.whole(1, Math.max(1, count)),
    dots = spec.plot.kind === 'dots',
    sized = spec.plot.kind === 'dots' && spec.plot.sized,
    kindNow: ChartKind = dots
      ? sized
        ? 'bubble'
        : 'scatter'
      : spec.plot.kind === 'blocks'
        ? spec.plot.drawn
        : spec.finance?.kind === 'bridge'
          ? 'bridge'
          : spec.finance?.kind === 'football_field'
            ? 'football_field'
            : spec.finance?.kind === 'gauge'
              ? 'gauge'
              : (stockKinds.find((kind) => spec.plot.kind === 'axes' && spec.plot.groups[0].kind === kind) ?? 'column')
  switch (c.whole(0, 13)) {
    case 0:
      return {
        edit: setChartData,
        input: { chart, data: inCells(c, dataFor(c, kindNow), cells) } satisfies InputOf<typeof setChartData>,
      }
    case 1:
      return {
        edit: addSeries,
        input: {
          chart,
          data: inCells(
            c,
            dots ? dataFor(c, kindNow) : { series: [{ name: 'More', values: c.numbers(count) }] },
            cells,
          ),
          kind: c.maybe(() => c.one(['line', 'column', 'area', 'bar'])),
          axis: c.maybe(() => c.one(['first', 'second'])),
        } satisfies InputOf<typeof addSeries>,
      }
    case 2:
      return {
        edit: addSeries,
        input: { chart, straight: c.chance(0.5) ? { at: c.whole(1, 200) } : { averageOf: pick() } } satisfies InputOf<
          typeof addSeries
        >,
      }
    case 3:
      return { edit: removeSeries, input: { chart, series: pick() } satisfies InputOf<typeof removeSeries> }
    case 4:
      return {
        edit: moveSeries,
        input: { chart, series: pick(), to: c.whole(1, 4) } satisfies InputOf<typeof moveSeries>,
      }
    case 5:
      return {
        edit: setSeries,
        input: {
          chart,
          series: 'all',
          kind: c.one(plainChartKinds),
          data: c.maybe((): Data => (dots ? { labels: labels(c, count) } : dataFor(c, 'scatter')), 0.2),
          mayLose: c.maybe(() => true),
        } satisfies InputOf<typeof setSeries>,
      }
    case 6:
      return {
        edit: setSeries,
        input: {
          chart,
          series: pick(),
          kind: c.maybe(() => c.one(['line', 'column', 'area'])),
          axis: c.maybe(() => c.one(['first', 'second'])),
        } satisfies InputOf<typeof setSeries>,
      }
    case 7:
      return {
        edit: setSeries,
        input: {
          chart,
          series: c.chance(0.2) ? 'all' : pick(),
          colour: c.maybe(() => colour(c)),
          width: c.maybe(() => c.one([0.5, 1.5, 3])),
          dash: c.maybe(() => c.one(['solid', 'dashed', 'longDash'])),
          markers: c.maybe(() => c.one(['none', 'circle', 'square']), 0.2),
          smooth: c.maybe(() => true, 0.1),
          labels: c.maybe(() => c.one([null, labelLook(c)])),
          labelTexts: c.maybe(() => labels(c, count), 0.2),
        } satisfies InputOf<typeof setSeries>,
      }
    case 8:
      return {
        edit: setSeries,
        input: {
          chart,
          series: pick(),
          name: c.maybe(() => text(c), 0.2),
          points: [
            {
              point: point(),
              colour: c.maybe(() => c.one([colour(c), null])),
              label: c.maybe(() => c.one(['Own text', null, labelLook(c)])),
              apart: c.maybe(() => 12, 0.1),
            },
          ],
        } satisfies InputOf<typeof setSeries>,
      }
    case 9:
    case 10: {
      const least = c.whole(-50, 50)
      return {
        edit: setAxis,
        input: {
          chart,
          axis: c.one(dots ? ['x', 'y'] : ['labels', 'values', 'values', 'second_values']),
          least: c.maybe(() => c.one([least, null])),
          most: c.maybe(() => c.one([least + c.whole(1, 500), null])),
          every: c.maybe(() => c.one([25, 50, null]), 0.2),
          log: c.maybe(() => c.one([10, null]), 0.2),
          format: c.maybe(() => c.one(['0.0', null])),
          title: c.maybe(() => c.one([text(c), null])),
          shown: c.maybe(() => c.chance(0.7)),
          labels: c.maybe(() => c.one(['low', 'next', 'none'])),
          backwards: c.maybe(() => c.chance(0.5), 0.2),
          unit: c.maybe(() => c.one([1_000, null]), 0.2),
          crosses: c.maybe(() => c.one(['auto', 'most', 3]), 0.2),
          gridlines: c.maybe(() => grid(c)),
          turned: c.maybe(() => c.one([-45, null]), 0.2),
          levels: c.maybe(() => 'one' as const, 0.1),
          labelEvery: c.maybe(() => 2, 0.1),
        } satisfies InputOf<typeof setAxis>,
      }
    }
    case 11:
      return {
        edit: setChartText,
        input: {
          chart,
          title: c.maybe(() => c.one([text(c), null])),
          titleWords: c.maybe(() => ({ size: 18, italic: true }), 0.2),
          labels: c.maybe(() => c.one([null, labelLook(c)]), 0.3),
          legend: c.maybe(() => c.one(['right', 'top', 'bottom', null])),
          legendLeavesOut: c.maybe(() => [pick()], 0.2),
          table: c.maybe(() => c.chance(0.6), 0.2),
        } satisfies InputOf<typeof setChartText>,
      }
    case 12:
      return {
        edit: setChartStyle,
        input: {
          chart,
          colours: c.maybe(() => [colour(c), colour(c)]),
          gap: c.maybe(() => c.whole(0, 500), 0.2),
          overlap: c.maybe(() => c.whole(-100, 100), 0.1),
          gridlines: c.maybe(() => grid(c), 0.3),
          background: c.maybe(() => c.one(['none' as const, colour(c)]), 0.3),
          size: c.maybe(() => c.whole(6, 24), 0.3),
          font: c.maybe(() => 'Georgia', 0.1),
          hole: c.maybe(() => 40, 0.1),
          turned: c.maybe(() => 90, 0.1),
          blanks: c.maybe(() => c.one(['gap', 'zero', 'joined']), 0.2),
        } satisfies InputOf<typeof setChartStyle>,
      }
    default:
      return kindNow === 'bridge'
        ? {
            edit: setFinanceParts,
            input: { chart, totals: [1, ...(c.chance(0.6) ? [point()] : [])] } satisfies InputOf<
              typeof setFinanceParts
            >,
          }
        : kindNow === 'football_field'
          ? {
              edit: setFinanceParts,
              input: {
                chart,
                middle: c.chance(0.3) ? null : Array.from({ length: count }, () => c.whole(31, 40)),
                low: c.maybe(() => Array.from({ length: count }, () => c.whole(1, 30))),
              } satisfies InputOf<typeof setFinanceParts>,
            }
          : spec.finance?.kind === 'growth'
            ? {
                edit: setFinanceParts,
                input: {
                  chart,
                  growth: { from: 1, to: point(), periods: c.maybe(() => c.one([3, null])) },
                } satisfies InputOf<typeof setFinanceParts>,
              }
            : { edit: copyChart, input: { chart, to: on } satisfies InputOf<typeof copyChart> }
  }
}

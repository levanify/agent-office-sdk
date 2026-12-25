import { bubbleSizing, type BubbleSizing } from '../../charts/bubble-size.ts'
import { analysisOf, errorRanges, type ErrorRanges, type Analysed } from '../../charts/series-analysis.ts'
import { areaBlanks, type AreaBlanks } from '../../charts/area-blanks.ts'
import { attribute, child, type Element } from '@office/ooxml'
import { canSwitchPoints, plainChartKinds } from '../../charts/kind-options.ts'
import { openChart } from '../../charts/chart-files.ts'
import { barSpacing, percentageBase } from '../../charts/chart-scales.ts'
import { chartSays } from '../../charts/chart-says.ts'
import type { Dots, Labels, LabelPlace, Line, LineBlanks, Rows } from '../../charts/chart-spec.ts'
import { clustered, linesOf, type Chart } from '../../charts/chart.ts'
import { bridgeConnectors } from '../../charts/finance-data.ts'
import { gaugeTarget } from '../../charts/gauge-values.ts'
import { derivedNumbers } from '../../charts/derived.ts'
import { labelTextsOf, withHeadings } from '../../charts/formats-of-values.ts'
import { nameOf, shownSeries } from '../../charts/find-in-chart.ts'
import { stockColoursIn, type StockColour } from '../../charts/stock.ts'
import { dashNamed, themeNamed } from '../../charts/looks.ts'
import type { HasCharts } from '../../charts/has-charts.ts'

import { gridOfChart, gridText, type GridOfChart } from './grid-data.ts'
import { seriesSteps, type SeriesSteps } from '../../charts/series-steps.ts'
export { dataOfGrid, gridOfChart, readCell, type GridOfChart } from './grid-data.ts'
export type SeriesInk = string | { readonly theme: string }
export interface SeriesCells {
  readonly name: string
  readonly values: string
  readonly x?: string | undefined
  readonly size?: string | undefined
}
export interface SeriesFacts {
  readonly seriesId: number
  readonly steps: SeriesSteps | undefined
  readonly lineBlanks?: LineBlanks | 'chart'
  readonly dots?: readonly string[]
  readonly canBindErrors: boolean
  readonly analysis: Analysed & { readonly ranges?: ErrorRanges | undefined }
  readonly count: number
  readonly canFit: boolean
  readonly name: string
  readonly kind: string
  readonly axis: 'first' | 'second'
  readonly smooth: boolean
  readonly labels: readonly string[]
  readonly labelPlace: LabelPlace | undefined
  readonly labelFormat: string
  readonly ink: SeriesInk | undefined
  readonly width: number | undefined
  readonly dash: string
  readonly marker: string
  readonly derived: boolean
  readonly cells: SeriesCells | undefined
}
export interface AxisFacts {
  readonly numbers: boolean
  readonly least: number | undefined
  readonly most: number | undefined
  readonly every: number | undefined
  readonly log: boolean
  readonly title: string
  readonly format: string
  readonly shown: boolean
  readonly grid: boolean
  readonly backwards: boolean
  readonly unit: number | undefined
  readonly labels: 'next' | 'low' | 'high' | 'none'
}
export interface GaugeInk {
  readonly series: number
  readonly point: number
  readonly name: string
  readonly ink: SeriesInk | undefined
}
export interface ChartFacts {
  readonly editable: boolean
  readonly canSwitchPoints: boolean
  readonly why: string
  readonly kind: string
  readonly finance: 'bridge' | 'football_field' | 'stacked_totals' | 'growth' | 'gauge' | undefined
  readonly gauge?: readonly GaugeInk[] | undefined
  readonly title: string
  readonly notes: readonly string[]
  readonly legend: 'right' | 'left' | 'top' | 'bottom' | 'corner' | 'none'
  readonly table: boolean
  readonly areaBlanks?: AreaBlanks | undefined
  readonly blanks: 'gap' | 'zero' | 'joined'
  readonly slicePin?: { readonly series: number; readonly point: number; readonly endAt: number }
  readonly bubbleSize?: BubbleSizing['bubbleSize']
  readonly bubbleScale?: number
  readonly percentageBase?: ReturnType<typeof percentageBase>
  readonly alignClusterLabels?: boolean
  readonly stock?: readonly StockColour[] | undefined
  readonly gap: number | undefined
  readonly series: readonly SeriesFacts[]
  readonly axes: Readonly<Partial<Record<AxisName, AxisFacts>>>
  readonly grid: GridOfChart
  readonly connectors?: Pick<SeriesFacts, 'width' | 'dash' | 'ink'> | undefined
  readonly totals: readonly number[]
  readonly growth:
    | { readonly series: number; readonly from: number; readonly to: number; readonly periods: number | undefined }
    | undefined
  readonly labelCells: string | undefined
  readonly hole: number | undefined
  readonly turned: number | undefined
  readonly overlap: number | undefined
  readonly points: readonly string[]
  readonly links: HasCharts['margin']['links']
}
export const axisNames = ['labels', 'values', 'second_values'] as const
export type AxisName = (typeof axisNames)[number]
const nothing = {
  editable: false,
  canSwitchPoints: false,
  kind: '',
  finance: undefined,
  title: '',
  notes: [],
  legend: 'none',
  table: false,
  blanks: 'gap',
  gap: undefined,
  series: [],
  axes: {},
  grid: { kind: 'table', heads: [], rows: [], fixedHeads: true },
  totals: [],
  growth: undefined,
  labelCells: undefined,
  hole: undefined,
  turned: undefined,
  overlap: undefined,
  points: [],
  links: [],
} as const
const pointsWide = 12_700
function inkIn(look: Element | undefined): SeriesInk | undefined {
  const fill = look === undefined ? undefined : child(look, 'a:solidFill'),
    theme = fill === undefined ? undefined : child(fill, 'a:schemeClr'),
    fixed = fill === undefined ? undefined : child(fill, 'a:srgbClr'),
    named = theme === undefined ? undefined : attribute(theme, 'val'),
    code = fixed === undefined ? undefined : attribute(fixed, 'val')
  return named !== undefined ? { theme: themeNamed(named) } : code === undefined ? undefined : `#${code}`
}
function lineLook(
  { look, marker }: Line | Dots,
  isLine: boolean,
): Pick<SeriesFacts, 'ink' | 'width' | 'dash' | 'marker'> {
  const line = look === undefined ? undefined : child(look, 'a:ln'),
    wide = line === undefined ? undefined : attribute(line, 'w'),
    dashed = line === undefined ? undefined : child(line, 'a:prstDash'),
    symbol = marker === undefined ? undefined : child(marker, 'c:symbol')
  return {
    ink: isLine ? inkIn(line) : inkIn(look),
    width: wide === undefined ? undefined : Number(wide) / pointsWide,
    dash: dashNamed(dashed === undefined ? 'solid' : (attribute(dashed, 'val') ?? 'solid')),
    marker: symbol === undefined ? 'auto' : (attribute(symbol, 'val') ?? 'auto'),
  }
}
function connectorFacts(spec: Chart['spec']): ChartFacts['connectors'] {
  if (spec.finance?.kind !== 'bridge') return undefined
  const joins = bridgeConnectors(spec.finance),
    looks = linesOf(spec)
      .filter((line) => joins.includes(line.number))
      .map((line) => lineLook(line, true)),
    [one] = looks
  if (one === undefined) return undefined
  const colour = (ink: SeriesInk | undefined) => (typeof ink === 'string' ? ink : ink?.theme)
  return {
    width: looks.every((look) => look.width === one.width) ? one.width : undefined,
    dash: looks.every((look) => look.dash === one.dash) ? one.dash : 'mixed',
    ink: looks.every((look) => colour(look.ink) === colour(one.ink)) ? one.ink : undefined,
  }
}
function gaugeInks({ finance, plot }: Chart['spec'], names: readonly string[]): ChartFacts['gauge'] {
  if (finance?.kind !== 'gauge' || plot.kind !== 'rings') return undefined
  return plot.series.flatMap((line, i) =>
    plot.rows.keys.flatMap((key, row) =>
      gaugeTarget(finance, line.number, row) === undefined && !(row === 0 && line.number === finance.parts.value)
        ? []
        : [
            {
              series: i + 1,
              point: row + 1,
              name: names[row] ?? '',
              ink: inkIn(line.points.find((p) => p.key === key)?.parts.find((e) => e.name === 'c:spPr')),
            },
          ],
    ),
  )
}
const labelLook = (labels: Labels | undefined): Pick<SeriesFacts, 'labels' | 'labelPlace' | 'labelFormat'> =>
  labels === undefined || labels.gone
    ? { labels: [], labelPlace: undefined, labelFormat: '' }
    : {
        labels: labels.shows,
        labelPlace: labels.place,
        labelFormat: labels.format === undefined || labels.format.linked ? '' : labels.format.code,
      }
type SaysCells = (from: string) => string
function cellsOf(s: Line | Dots, says: SaysCells): SeriesCells | undefined {
  const { from } = 'keys' in s ? s.y : s.values,
    said = (text: string | undefined): string | undefined => (text === undefined ? undefined : says(text))
  return from === undefined
    ? undefined
    : {
        name: said(s.name?.from) ?? '',
        values: says(from),
        ...('keys' in s ? { x: said(s.x.from), size: said(s.size?.from) } : {}),
      }
}
export function sourceOf({ series, labelCells, grid }: ChartFacts): Readonly<Record<string, unknown>> | undefined {
  const given = series.filter((s) => !s.derived),
    rows = given.flatMap(({ cells, name }) =>
      cells === undefined ? [] : [{ name: cells.name === '' ? name : `=${cells.name}`, cells }],
    )
  if (rows.length !== given.length) return undefined
  return grid.kind === 'dots'
    ? {
        points: rows.map(({ name, cells: { x, values, size } }) => ({
          name,
          x: x ?? values,
          y: values,
          ...(size === undefined ? {} : { size }),
        })),
      }
    : {
        ...(labelCells === undefined ? {} : { labels: labelCells }),
        series: rows.map(({ name, cells }) => ({ name, values: cells.values })),
      }
}
type Axis = NonNullable<Extract<Chart['spec']['plot'], { readonly kind: 'axes' }>['second']>['y']
const axisFacts = (a: Axis): AxisFacts => ({
  numbers: a.kind === 'numbers',
  least: a.least,
  most: a.most,
  every: a.every,
  log: a.log !== undefined,
  title: a.title?.text ?? '',
  format: a.format?.code ?? '',
  shown: !a.hidden,
  grid: a.grid !== undefined,
  backwards: a.backwards,
  unit: a.unit?.size,
  labels: a.labels,
})

function kindOf({ plot }: Chart['spec']): string {
  if (plot.kind === 'dots') return plot.sized ? 'bubble' : 'scatter'
  if (plot.kind === 'blocks') return plot.drawn
  if (plot.kind !== 'axes') return plot.kind === 'pie' ? 'pie' : 'doughnut'
  const [g] = plot.groups,
    name = `${g.stack === 'none' ? '' : `${g.stack}_`}${g.kind}`
  return plot.groups.length > 1 ? 'mixed' : (plainChartKinds.find((k) => k === name) ?? 'mixed')
}
const asStored: SaysCells = (from) => from
export function chartFacts(
  file: HasCharts,
  at: string,
  cellsSaid: SaysCells = asStored,
  fixedAddress: SaysCells = cellsSaid,
): ChartFacts | undefined {
  const files = file.charts.files(at),
    opened = files === undefined ? undefined : openChart(files)
  if (opened === undefined) return undefined
  if (opened.kind === 'kept') return { ...nothing, why: opened.why }
  const { chart } = opened,
    { spec } = chart,
    { plot, finance, legend } = spec,
    says = chartSays(chart),
    derived = derivedNumbers(spec),
    rows: Rows | undefined = plot.kind === 'dots' ? undefined : plot.rows,
    row = (key: number): number => (rows?.keys.indexOf(key) ?? -1) + 1
  const steps = seriesSteps(spec)
  const headings = rows === undefined ? undefined : withHeadings(rows.labels, 'display')
  const names =
    rows === undefined || headings === undefined
      ? []
      : rows.keys.map((_, i) => (headings.kind === 'none' ? String(i + 1) : labelTextsOf(headings, i, spec.from1904)))
  const pin = plot.kind === 'pie' || plot.kind === 'rings' ? plot.pin : undefined
  const bars = plot.kind === 'axes' ? plot.groups.find((g) => g.kind === 'column' || g.kind === 'bar') : undefined,
    spacing = bars === undefined ? undefined : barSpacing(bars)
  return {
    connectors: connectorFacts(spec),
    percentageBase: percentageBase(plot),
    ...(plot.kind === 'axes' && plot.groups.some(clustered)
      ? { alignClusterLabels: spec.alignClusterLabels ?? false }
      : {}),
    ...(pin === undefined
      ? {}
      : {
          slicePin: {
            series: shownSeries(spec).findIndex((s) => s.number === pin.series) + 1,
            point: row(pin.key),
            endAt: pin.endAt,
          },
        }),
    ...(plot.kind === 'dots' && plot.sized ? bubbleSizing(plot) : {}),
    editable: true,
    canSwitchPoints: canSwitchPoints(plot),
    why: '',
    kind: kindOf(spec),
    finance: finance?.kind,
    gauge: gaugeInks(spec, names),
    title: spec.title?.text ?? '',
    notes: says.notes,
    legend: legend?.side ?? 'none',
    table: spec.table !== undefined,
    blanks: spec.blanks,
    areaBlanks:
      plot.kind === 'axes' && plot.groups.some((g) => g.kind === 'area' && g.stack !== 'none')
        ? areaBlanks(spec.keptInside)
        : undefined,
    stock: stockColoursIn(spec),
    gap: spacing?.gap,
    series: shownSeries(spec).map((s, i) => {
      const group =
        plot.kind === 'axes' ? plot.groups.find((g) => g.series.some((line) => line.number === s.number)) : undefined
      const kind = group?.kind ?? '',
        on = group?.on ?? 'first',
        count = 'keys' in s ? s.keys.length : plot.kind === 'dots' ? 0 : plot.rows.keys.length
      const canFit = finance === undefined && (plot.kind === 'dots' ? !plot.sized : group?.stack === 'none')
      const dots =
        'keys' in s
          ? {
              dots: s.keys.map(
                (_, index) =>
                  s.labels?.cells?.texts[index] ?? `(${gridText(s.x.values[index])}, ${gridText(s.y.values[index])})`,
              ),
            }
          : {}
      const policy =
        kind === 'line' && group?.stack === 'none' && !('keys' in s)
          ? { lineBlanks: s.lineBlanks ?? ('chart' as const) }
          : {}
      return {
        seriesId: s.number,
        steps: steps.get(s.number),
        ...dots,
        ...policy,
        analysis: {
          ...analysisOf(s.kept, count),
          ranges: file.kind === 'sheet' ? errorRanges(s.kept, fixedAddress) : undefined,
        },
        canBindErrors: file.kind === 'sheet',
        canFit,
        count,
        name: nameOf(s, i),
        kind,
        axis: on,
        smooth: s.smooth,
        ...labelLook(s.labels),
        ...lineLook(s, kind === 'line' || plot.kind === 'dots'),
        derived: derived.has(s.number),
        cells: cellsOf(s, cellsSaid),
      }
    }),
    axes:
      plot.kind === 'axes' || plot.kind === 'dots'
        ? {
            labels: axisFacts(plot.first.x),
            values: axisFacts(plot.first.y),
            ...(plot.kind === 'axes' && plot.second !== undefined ? { second_values: axisFacts(plot.second.y) } : {}),
          }
        : {},
    grid: gridOfChart(chart),
    totals: finance?.kind === 'bridge' ? finance.totals.map(row) : [],
    growth:
      finance?.kind === 'growth'
        ? {
            series: shownSeries(spec).findIndex((s) => s.number === finance.series) + 1,
            from: row(finance.fromRow),
            to: row(finance.toRow),
            periods: finance.periods,
          }
        : undefined,
    labelCells: rows?.labels.from === undefined ? undefined : cellsSaid(rows.labels.from),
    hole: plot.kind === 'rings' ? plot.hole : undefined,
    turned: plot.kind === 'rings' || plot.kind === 'pie' ? plot.turned : undefined,
    overlap: spacing?.overlap,
    points: names,
    links: file.margin.links.filter((l) => l.at === at || l.at.startsWith(`${at}/`)),
  }
}

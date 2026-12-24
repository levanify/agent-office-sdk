import {
  addChart,
  type Chart,
  type ChartKind,
  ChartShelf,
  openChart,
  seededNumbers,
  setAxis,
  setChartStyle,
  setChartText,
  setSeries,
  shelfContext,
  type WritesCharts,
} from '@office/draw'
import { isRefusal } from '@office/core'
import { element, type Element } from '@office/ooxml'
import { Choices } from './choices.ts'

export type Cell = number | null | 'error'
export interface Limits {
  readonly least?: number
  readonly most?: number
  readonly every?: number
  readonly log?: number
  readonly backwards?: boolean
}
export interface Drawing {
  readonly kind: ChartKind
  readonly rows: number
  readonly series: readonly (readonly Cell[])[]
  readonly x: readonly (readonly number[])[]
  readonly sizes: readonly (readonly number[])[]
  readonly width: number
  readonly height: number
  readonly blanks: 'gap' | 'zero' | 'joined'
  readonly values: Limits
  readonly across: Limits
  readonly turnedRound: boolean
  readonly second: boolean
  readonly markers: boolean
}
export const colourOf = (series: number): string => `#0A0B0${series + 1}`
export const grids = { y: '#010203', z: '#010204', x: '#010205' } as const
const faulty = 987_654.25,
  kinds = [
    'column',
    'stacked_column',
    'percent_column',
    'bar',
    'stacked_bar',
    'percent_bar',
    'line',
    'area',
    'stacked_area',
    'percent_area',
    'pie',
    'doughnut',
    'scatter',
    'bubble',
    'combo',
    'bridge',
    'football_field',
    'stacked_with_totals',
    'growth_line',
  ] as const

type Shape = (c: Choices) => number
const shapes: readonly [Shape, ...Shape[]] = [
  (c) => c.whole(0, 100),
  (c) => c.whole(-50, 100),
  (c) => c.whole(-100, -1),
  (c) => 95 + c.whole(0, 50) / 10,
  (c) => -3_000 - c.whole(0, 90),
  () => 0,
  () => 7,
  () => -0.04,
  (c) => c.whole(1, 99) / 1e9,
  (c) => c.whole(1, 99) * 1e12,
  (c) => c.whole(-9, 9) * 1e307,
  (c) => 1e15 + c.whole(0, 3),
  (c) => 10 ** c.whole(-4, 9),
  (c) => c.one([-1, 1]) * 10 ** c.whole(-9, 12),
  (c) => c.whole(0, 1_000) / 1_000,
  (c) => c.one([0, 0, 0, 1e-300, 5e-324]),
  (c) => 1e300 * c.whole(1, 3),
]
const numbers = (c: Choices, count: number): readonly Cell[] => {
  const shape = c.one(shapes),
    empty = c.one([0, 0, 0.2, 0.7])
  return Array.from({ length: count }, (): Cell => (c.chance(empty) ? c.one([null, null, 'error']) : shape(c)))
}
function limits(c: Choices, near: readonly Cell[], logs: boolean): Limits {
  const seen = near.filter((v) => typeof v === 'number'),
    some = seen.length === 0 ? 1 : (seen[c.whole(0, seen.length - 1)] ?? 1),
    log = logs && c.chance(0.2) ? c.one([10, 2, 100, 3]) : undefined,
    fit = (v: number): number => (log === undefined ? v : Math.max(1e-200, Math.abs(v)))
  const least = c.maybe(() => fit(some - c.one([0, 1, 10, Math.abs(some)])), 0.15),
    most = c.maybe(() => fit(some + c.one([0, 1, 10, Math.abs(some)])), 0.15),
    every = log === undefined ? c.maybe(() => c.one([1, 0.5, 25, 1e-9, 1e20, 7]), 0.1) : undefined
  return {
    ...(least === undefined || (most !== undefined && least >= most) ? {} : { least }),
    ...(most === undefined ? {} : { most }),
    ...(every === undefined ? {} : { every }),
    ...(log === undefined ? {} : { log }),
    ...(c.chance(0.15) ? { backwards: true } : {}),
  }
}
export function randomDrawing(seed: number): Drawing {
  const next = seededNumbers(seed * 7_919 + 13)
  for (let i = 0; i < 5; i++) next()
  const c = new Choices(next),
    kind = c.one(kinds),
    dots = kind === 'scatter' || kind === 'bubble',
    rows = c.one([1, 1, 2, 3, 5, 8, 24, 70]),
    count = kind === 'bridge' || kind === 'pie' ? 1 : kind === 'football_field' || kind === 'combo' ? 2 : c.whole(1, 3),
    given = Array.from({ length: count }, () => numbers(c, rows)),
    series =
      kind === 'football_field'
        ? [
            given[0]?.map((v) => (typeof v === 'number' ? Math.abs(v) / 2 : 1)) ?? [],
            given[0]?.map((v) => (typeof v === 'number' ? Math.abs(v) : 1)) ?? [],
          ]
        : kind === 'pie' || kind === 'doughnut' || kind === 'growth_line'
          ? given.map((list) => list.map((v) => (typeof v === 'number' ? Math.abs(v) : v)))
          : given
  const x = dots ? series.map(() => numbers(c, rows).map((v) => (typeof v === 'number' ? v : 1))) : [],
    sizes = series.map(() => Array.from({ length: rows }, () => c.whole(0, 40)))
  return {
    kind,
    rows,
    series,
    x,
    sizes,
    width: c.one([480, 480, 480, 300, 120, 900, 2_000, 40, 9]),
    height: c.one([288, 288, 288, 160, 90, 500, 1_500, 32, 9]),
    blanks: c.one(['gap', 'gap', 'zero', 'joined']),
    values: limits(c, series.flat(), true),
    across: dots ? limits(c, x.flat(), true) : {},
    turnedRound: !dots && c.chance(0.15),
    second: c.chance(0.15),
    markers: c.chance(0.4),
  }
}

export const isLined = (d: Drawing): boolean => d.kind !== 'scatter' || d.second || !d.markers
const inked = (e: Element, colour: string): Element => ({
  ...e,
  children: e.children.map((child) =>
    typeof child === 'string'
      ? child
      : child.name === 'a:ln'
        ? element('a:ln', { w: '28575' }, [
            element('a:solidFill', {}, [element('a:srgbClr', { val: colour.slice(1) })]),
          ])
        : child,
  ),
})
const lined = (e: Element, series = -1): Element => ({
  ...e,
  children: e.children.map((child, i) =>
    typeof child === 'string'
      ? child
      : child.name === 'c:ser'
        ? lined(child, e.children.slice(0, i).filter((c) => typeof c !== 'string' && c.name === 'c:ser').length)
        : child.name === 'c:spPr' && series >= 0
          ? inked(child, colourOf(series))
          : child.name === 'c:marker'
            ? child
            : lined(child),
  ),
})
const mended = (e: Element): Element => ({
  ...e,
  children:
    e.name === 'c:v' && e.children[0] === String(faulty)
      ? ['#N/A']
      : e.children.map((child) => (typeof child === 'string' ? child : mended(child))),
})
interface Edit {
  readonly prepare: typeof addChart.prepare
}
export function chartFor(d: Drawing): Chart | string {
  const shelf: ChartShelf = new ChartShelf('deck'),
    dots = d.kind === 'scatter' || d.kind === 'bubble',
    filled = d.series.map((list) => list.map((v) => (v === 'error' ? faulty : v))),
    round = d.kind === 'pie' || d.kind === 'doughnut',
    names = d.series.map((_, i) => `S${i + 1}`)
  const go = (edit: Edit, input: object): string | undefined => {
    const file: WritesCharts<string> = shelf,
      ready = edit.prepare(
        file,
        shelf.names[0] === undefined ? input : { chart: shelf.names[0], ...input },
        shelfContext(),
      )
    if (isRefusal(ready)) return `${ready.refused}: ${ready.message}`
    ready.run(file)
    return undefined
  }
  const data = dots
    ? {
        points: filled.map((y, i) => ({
          name: names[i],
          x: d.x[i],
          y,
          size: d.kind === 'bubble' ? d.sizes[i] : undefined,
        })),
      }
    : {
        labels: Array.from({ length: d.rows }, (_, i) => `L${i + 1}`),
        series: filled.map((values, i) => ({ name: names[i], values })),
      }
  const steps: readonly (readonly [Edit, object])[] = [
    [addChart, { on: 'page', kind: d.kind, data }],
    [
      setChartText,
      {
        title: null,
        legend: null,
        ...(['bridge', 'football_field', 'growth_line', 'stacked_with_totals'].includes(d.kind)
          ? {}
          : { labels: { shows: ['value'], format: '"v"General', words: { size: 2 } } }),
      },
    ],
    [setChartStyle, { blanks: d.blanks }],
    ...(round
      ? []
      : ([
          [
            setAxis,
            {
              axis: dots ? 'y' : 'values',
              shown: true,
              labels: 'low',
              format: axisFormat('y', d.series.flat()),
              gridlines: grids.y,
              ...(d.kind.startsWith('percent') ? {} : { least: null, most: null }),
              ...d.values,
            },
          ],
          [
            setAxis,
            dots
              ? { axis: 'x', format: axisFormat('x', d.x.flat()), gridlines: grids.x, ...d.across }
              : { axis: 'labels', backwards: d.turnedRound },
          ],
        ] as const)),
    ...(hasOwnColours(d)
      ? names.map(
          (series, i) =>
            [
              setSeries,
              {
                series,
                colour: colourOf(i),
                ...(d.kind === 'line' || d.kind === 'scatter' ? { markers: d.markers ? 'square' : 'none' } : {}),
                ...(d.kind === 'combo' && i === 1 ? { axis: d.second ? 'second' : 'first' } : {}),
              },
            ] as const,
        )
      : []),
    ...(d.kind === 'combo' && d.second
      ? [[setAxis, { axis: 'second_values', format: axisFormat('z', d.series[1] ?? []), gridlines: grids.z }] as const]
      : []),
  ]
  for (const [edit, input] of steps) {
    const refused = go(edit, input)
    if (refused !== undefined) return refused
  }
  const files = shelf.charts.files(shelf.names[0] ?? ''),
    opened =
      files === undefined
        ? undefined
        : openChart({ ...files, xml: mended(d.kind === 'scatter' && isLined(d) ? lined(files.xml) : files.xml) })
  return opened?.kind === 'editable' ? opened.chart : 'cannot be read'
}
export const hasOwnColours = ({ kind }: Drawing): boolean =>
  !['pie', 'doughnut', 'bridge', 'football_field', 'stacked_with_totals', 'growth_line'].includes(kind)
function axisFormat(sign: string, cells: readonly Cell[]): string {
  const seen = cells.filter((v) => typeof v === 'number').toSorted((a, b) => a - b),
    least = seen[0] ?? 0,
    most = seen.at(-1) ?? 0
  return most / 2 - least / 2 < Math.max(Math.abs(most), Math.abs(least)) * 1e-5
    ? `"${sign}"0.00000000000000E+00`
    : `"${sign}"General`
}

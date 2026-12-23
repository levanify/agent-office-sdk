import type { BlockKind, LabelContent, LabelPlace } from './chart-spec.ts'

export type Drawn =
  | 'area'
  | 'column'
  | 'bar'
  | 'stacked column'
  | 'stacked bar'
  | 'line'
  | 'dots'
  | 'bubble'
  | 'pie'
  | 'rings'
  | 'radar'
  | 'filled_radar'
  | BlockKind
  | 'candlestick'
  | 'high_low_close'
export interface KindRule {
  readonly element: string
  readonly series: string
  readonly places: readonly LabelPlace[]
  readonly usual: LabelPlace | undefined
  readonly shows: readonly LabelContent[]
  readonly marker: boolean
  readonly smooth: boolean
  readonly stroked: boolean
}
const plain: readonly LabelContent[] = ['value', 'category', 'series', 'key'],
  round: readonly LabelContent[] = ['value', 'category', 'series', 'key', 'percent'],
  sized: readonly LabelContent[] = ['value', 'category', 'series', 'key', 'size']
const around: readonly LabelPlace[] = ['above', 'below', 'left', 'right', 'centre'],
  inside: readonly LabelPlace[] = ['centre', 'inside_end', 'inside_base'],
  outside: readonly LabelPlace[] = ['outside_end', 'centre', 'inside_end', 'inside_base']
const nowhere: readonly LabelPlace[] = [],
  aroundPie: readonly LabelPlace[] = ['best', 'centre', 'inside_end', 'outside_end']

const stock: Readonly<KindRule> = {
  element: 'c:stockChart',
  series: 'line series',
  places: around,
  usual: 'right',
  shows: plain,
  marker: true,
  smooth: true,
  stroked: true,
}

export const kindRules: Readonly<Record<Drawn, KindRule>> = {
  area: {
    element: 'c:areaChart',
    series: 'area series',
    places: nowhere,
    usual: undefined,
    shows: plain,
    marker: false,
    smooth: false,
    stroked: false,
  },
  column: {
    element: 'c:barChart',
    series: 'bar series',
    places: outside,
    usual: 'outside_end',
    shows: plain,
    marker: false,
    smooth: false,
    stroked: false,
  },
  bar: {
    element: 'c:barChart',
    series: 'bar series',
    places: outside,
    usual: 'outside_end',
    shows: plain,
    marker: false,
    smooth: false,
    stroked: false,
  },
  'stacked column': {
    element: 'c:barChart',
    series: 'bar series',
    places: inside,
    usual: 'centre',
    shows: plain,
    marker: false,
    smooth: false,
    stroked: false,
  },
  'stacked bar': {
    element: 'c:barChart',
    series: 'bar series',
    places: inside,
    usual: 'centre',
    shows: plain,
    marker: false,
    smooth: false,
    stroked: false,
  },
  line: {
    element: 'c:lineChart',
    series: 'line series',
    places: around,
    usual: 'above',
    shows: plain,
    marker: true,
    smooth: true,
    stroked: true,
  },
  dots: {
    element: 'c:scatterChart',
    series: 'dots series',
    places: around,
    usual: 'right',
    shows: plain,
    marker: true,
    smooth: true,
    stroked: false,
  },
  bubble: {
    element: 'c:bubbleChart',
    series: 'bubble series',
    places: around,
    usual: 'right',
    shows: sized,
    marker: false,
    smooth: false,
    stroked: false,
  },
  pie: {
    element: 'c:pieChart',
    series: 'pie series',
    places: aroundPie,
    usual: 'outside_end',
    shows: round,
    marker: false,
    smooth: false,
    stroked: false,
  },
  radar: {
    element: 'c:radarChart',
    series: 'radar series',
    places: ['outside_end'],
    usual: 'outside_end',
    shows: plain,
    marker: true,
    smooth: false,
    stroked: true,
  },
  filled_radar: {
    element: 'c:radarChart',
    series: 'filled radar series',
    places: ['outside_end'],
    usual: 'outside_end',
    shows: plain,
    marker: false,
    smooth: false,
    stroked: false,
  },
  candlestick: stock,
  high_low_close: stock,
  rings: {
    element: 'c:doughnutChart',
    series: 'pie series',
    places: nowhere,
    usual: undefined,
    shows: round,
    marker: false,
    smooth: false,
    stroked: false,
  },
  funnel: {
    element: 'cx:series',
    series: 'block series',
    places: outside,
    usual: 'centre',
    shows: ['value', 'category', 'series'],
    marker: false,
    smooth: false,
    stroked: false,
  },
  treemap: {
    element: 'cx:series',
    series: 'block series',
    places: inside,
    usual: 'inside_end',
    shows: ['value', 'category', 'series'],
    marker: false,
    smooth: false,
    stroked: false,
  },
  sunburst: {
    element: 'cx:series',
    series: 'block series',
    places: inside,
    usual: 'centre',
    shows: ['value', 'category', 'series'],
    marker: false,
    smooth: false,
    stroked: false,
  },
}
export const placeWords: ReadonlyMap<LabelPlace, string> = new Map([
  ['above', 't'],
  ['below', 'b'],
  ['left', 'l'],
  ['right', 'r'],
  ['centre', 'ctr'],
  ['inside_end', 'inEnd'],
  ['inside_base', 'inBase'],
  ['outside_end', 'outEnd'],
  ['best', 'bestFit'],
])
export const contentWords: ReadonlyMap<LabelContent, string> = new Map([
  ['key', 'c:showLegendKey'],
  ['value', 'c:showVal'],
  ['category', 'c:showCatName'],
  ['series', 'c:showSerName'],
  ['percent', 'c:showPercent'],
  ['size', 'c:showBubbleSize'],
])
export const limits = { series: 255, points: 1_048_576, log: [2, 1000], markerSize: [2, 72] } as const
export const builtInUnits: ReadonlyMap<number, string> = new Map([
  [100, 'hundreds'],
  [1_000, 'thousands'],
  [10_000, 'tenThousands'],
  [100_000, 'hundredThousands'],
  [1_000_000, 'millions'],
  [10_000_000, 'tenMillions'],
  [100_000_000, 'hundredMillions'],
  [1_000_000_000, 'billions'],
  [1_000_000_000_000, 'trillions'],
])

export const uris = {
  ours: '{4C1D0E52-7C1B-4B57-9B4B-0A8D5F2E7A10}',
  labelRange: '{02D57815-91ED-43cb-92C2-25804820EDAC}',
  labels: '{CE6537A1-D6FC-4f65-9D91-7224C49458BB}',
  gaps: '{56B9EC1D-385E-4148-901F-78D8002777C0}',
  unique: '{C3380CC4-5D6E-409C-BE32-E72D297353CC}',
} as const
export const ourNamespace = 'https://agentoffice.dev/chart/2026'
export const errorTexts: ReadonlySet<string> = new Set([
  '#NULL!',
  '#DIV/0!',
  '#VALUE!',
  '#REF!',
  '#NAME?',
  '#NUM!',
  '#N/A',
  '#GETTING_DATA',
  '#SPILL!',
  '#CALC!',
  '#FIELD!',
  '#BLOCKED!',
  '#UNKNOWN!',
  '#BUSY!',
  '#CONNECT!',
])

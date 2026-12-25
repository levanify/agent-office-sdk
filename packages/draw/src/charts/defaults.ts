import type { NonEmpty } from '@office/core'
import { element, type Element } from '@office/ooxml'
import { value } from './assembled.ts'
import { kindRules, type Drawn } from './chart-rules.data.ts'
import { isStock } from './chart-spec.ts'
import type { Axes, Axis, Data, Labels, Legend, NumberLook, RowLabels, Title, Value } from './chart-spec.ts'
import type { ChartTheme } from './theme-colours.ts'
import {
  richText,
  withFill,
  withLine,
  withWords,
  words,
  type Colour,
  type DashName,
  type ThemeColour,
  type WordChange,
} from './looks.ts'
import { largest } from './largest.ts'

export interface House {
  readonly size: number
  readonly background: boolean
  readonly from1904?: boolean
  readonly theme: () => ChartTheme
}
const accents = ['accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6'] as const
export const clusterSpacing = { gap: 80, overlap: -5 } as const
export const quiet: Readonly<ThemeColour> = { theme: 'dark1', lighter: 0.35 }
export const faint: Readonly<ThemeColour> = { theme: 'dark1', lighter: 0.85 }
export const axisGrey: Readonly<ThemeColour> = { theme: 'dark1', lighter: 0.65 }

export function seriesColour(number: number): ThemeColour {
  const theme = accents[number % accents.length] ?? 'accent1',
    round = Math.floor(number / accents.length) % 4
  return round === 0
    ? { theme }
    : round === 1
      ? { theme, darker: 0.4 }
      : round === 2
        ? { theme, lighter: 0.4 }
        : { theme, darker: 0.2 }
}
export const filled = (colour: Colour): Element => withLine(withFill(undefined, colour), { colour: 'none' })
export const drawnLine = (colour: Colour, width = 2.25, dash?: DashName): Element => {
  const look = withLine(undefined, { colour, width, dash }),
    line = look.children[0]
  return line === undefined || typeof line === 'string'
    ? look
    : {
        ...look,
        children: [
          { ...line, attributes: { ...line.attributes, cap: 'rnd' }, children: [...line.children, element('a:round')] },
        ],
      }
}
export const unseen = (): Element => withLine(withFill(undefined, 'none'), { colour: 'none' })
export const markerOf = (symbol: string, size: number, colour: Colour): Element =>
  element('c:marker', {}, [
    value('c:symbol', symbol),
    value('c:size', size),
    withLine(withFill(undefined, colour), { colour: { theme: 'light1' }, width: 0.75 }),
  ])
export const noMarker = (): Element => element('c:marker', {}, [value('c:symbol', 'none')])
const sliceLook = (): Element => withLine(undefined, { colour: { theme: 'light1' }, width: 1 })
export const ownColours: ReadonlySet<Drawn> = new Set<Drawn>(['pie', 'rings', 'treemap', 'sunburst'])
export const seriesLook = (drawn: Drawn, number: number, colour: Colour = seriesColour(number)): Element =>
  kindRules[drawn].stroked && !isStock(drawn)
    ? drawnLine(colour)
    : drawn === 'dots' || isStock(drawn)
      ? withLine(undefined, { colour: 'none' })
      : ownColours.has(drawn)
        ? sliceLook()
        : filled(colour)
export const seriesKept = (drawn: Drawn): readonly Element[] =>
  drawn === 'column' || drawn === 'bar' || drawn === 'stacked column' || drawn === 'stacked bar' || drawn === 'bubble'
    ? [value('c:invertIfNegative', false)]
    : []

export const chartWords = (house: House): Element => words({ size: house.size, colour: quiet })
export const makeTitle = (text: string, change: WordChange, left: boolean): Title => ({
  text,
  rich: richText(text, words(change)),
  overlay: false,
  words: undefined,
  layout: left
    ? element('c:layout', {}, [
        element('c:manualLayout', {}, [
          value('c:xMode', 'edge'),
          value('c:yMode', 'edge'),
          value('c:x', 0.01),
          value('c:y', 0.015),
        ]),
      ])
    : undefined,
})
export const chartTitle = (text: string, house: House): Title =>
  makeTitle(text, { size: house.size + 2, bold: true, colour: { theme: 'dark1' } }, true)
export const axisTitle = (text: string, size: number, upright: boolean): Title =>
  makeTitle(text, { size, bold: false, colour: quiet, ...(upright ? { turned: -90 } : {}) }, false)
export const legendAt = (side: Legend['side']): Legend => ({ side, overlay: false, leftOut: [], kept: [] })

const plainAxis = {
  hidden: false,
  backwards: false,
  marks: 'none',
  minorMarks: 'none',
  labels: 'next',
  crosses: 'auto',
  between: true,
  kept: [],
} as const
export function usualAxes(labels: RowLabels, format: string | undefined, flat: boolean, grid: boolean): Axes {
  const dates = labels.kind === 'numbers' && datesIn(labels),
    auto = labels.formats === undefined,
    kept = dates
      ? [value('c:auto', true), value('c:lblOffset', 100), value('c:baseTimeUnit', dateStep(labels.levels[0] ?? []))]
      : [value('c:auto', auto), value('c:lblAlgn', 'ctr'), value('c:lblOffset', 100), value('c:noMultiLvlLbl', false)]
  const x: Axis = {
    ...plainAxis,
    kind: dates ? 'dates' : 'labels',
    side: flat ? 'left' : 'bottom',
    labels: 'low',
    look: withLine(withFill(undefined, 'none'), { colour: axisGrey, width: 0.75 }),
    format: { code: labels.format ?? 'General', linked: true },
    kept,
  }
  const y: Axis = {
    ...plainAxis,
    kind: 'numbers',
    side: flat ? 'bottom' : 'left',
    look: withLine(withFill(undefined, 'none'), { colour: 'none' }),
    grid: grid ? { look: withLine(undefined, { colour: faint, width: 0.5 }) } : undefined,
    format: linkedFormat(format),
  }
  return { x, y }
}
function labelledAxes(labels: RowLabels, format: string | undefined): Axes {
  const { x, y } = usualAxes(
    { kind: labels.kind === 'none' ? 'none' : 'text', levels: labels.levels, formats: labels.formats ?? [] },
    format,
    false,
    true,
  )
  return { x: { ...x, format: { code: labels.format ?? 'General', linked: true } }, y }
}
export function radarAxes(labels: RowLabels, format: string | undefined): Axes {
  const { x, y } = labelledAxes(labels, format)
  return { x: { ...x, grid: y.grid }, y }
}
export function stockAxes(labels: RowLabels, format: string | undefined): Axes {
  const [level = []] = labels.levels,
    days = level.filter((v) => typeof v === 'number' && Number.isInteger(v)).toSorted((a, b) => Number(a) - Number(b)),
    sorted = { ...labels, levels: [days] }
  return labels.kind === 'numbers' && days.length === level.length && datesIn(sorted)
    ? usualAxes(sorted, format, false, true)
    : labelledAxes(labels, format)
}
export const dotAxes = (x: string | undefined, y: string | undefined): Axes => {
  const line = withLine(withFill(undefined, 'none'), { colour: axisGrey, width: 0.75 }),
    grid = { look: withLine(undefined, { colour: faint, width: 0.5 }) }
  return {
    x: {
      ...plainAxis,
      kind: 'numbers',
      side: 'bottom',
      labels: 'low',
      look: line,
      between: false,
      format: linkedFormat(x),
    },
    y: {
      ...plainAxis,
      kind: 'numbers',
      side: 'left',
      labels: 'low',
      look: withLine(withFill(undefined, 'none'), { colour: 'none' }),
      grid,
      between: false,
      format: linkedFormat(y),
    },
  }
}
export const secondAxes = (first: Axes, format: string | undefined): Axes => ({
  x: { ...first.x, hidden: true, title: undefined, grid: undefined, minorGrid: undefined },
  y: {
    ...plainAxis,
    kind: 'numbers',
    side: first.y.side === 'bottom' ? 'top' : 'right',
    crosses: 'most',
    look: first.y.look,
    words: first.y.words,
    format: linkedFormat(format),
  },
})
export const linkedFormat = (code: string | undefined): NumberLook => ({ code: code ?? 'General', linked: true })
const daysIn = (values: readonly Value[]): readonly number[] => {
  const days = values.filter((v) => typeof v === 'number')
  return days.slice(1).map((v, i) => v - (days[i] ?? 0))
}
export const dateStep = (values: readonly Value[]): string => {
  const least = daysIn(values).reduce((gap, days) => Math.min(gap, days), Infinity)
  return least >= 360 ? 'years' : least >= 28 ? 'months' : 'days'
}
export const showsDates = (format: string | undefined): boolean =>
  format !== 'General' && /[dmy]/i.test((format ?? '').replace(/"[^"]*"|\[[^\][]*\]|\\./g, ''))
export const datesIn = (labels: RowLabels): boolean => {
  const steps = daysIn(labels.levels[0] ?? [])
  return showsDates(labels.format) && labels.formats === undefined && steps.length > 0 && steps.every((d) => d > 0)
}

export const plainLabels = (place: Labels['place'], change: Partial<Labels> = {}): Labels => ({
  gone: false,
  shows: ['value'],
  place,
  points: [],
  kept: [],
  ...change,
})
export function niceFormat(values: readonly Value[]): string {
  const all = values.filter((v) => typeof v === 'number').map((n) => Math.abs(n)),
    most = largest(all)
  if (most >= 1_000) return '#,##0'
  if (all.every(Number.isInteger)) return 'General'
  return most >= 10 ? '#,##0.0' : '0.00'
}
export const withNiceFormat = (data: Data): Data =>
  data.format !== undefined && data.format !== 'General' ? data : { ...data, format: niceFormat(data.values) }
export const withFormat = (data: Data): Data =>
  data.from === undefined ? withNiceFormat(data) : { ...data, format: data.format ?? 'General' }
export const someSeries = <T>(list: readonly T[], otherwise: NonEmpty<T>): NonEmpty<T> => {
  const [first, ...rest] = list
  return first === undefined ? otherwise : [first, ...rest]
}
export const smaller = (look: Element | undefined, size: number): Element => withWords(look, { size })
export const innerLayout = (x: number, y: number, w: number, h: number): Element =>
  element('c:layout', {}, [
    element('c:manualLayout', {}, [
      element('c:layoutTarget', { val: 'inner' }),
      element('c:xMode', { val: 'edge' }),
      element('c:yMode', { val: 'edge' }),
      element('c:x', { val: x }),
      element('c:y', { val: y }),
      element('c:w', { val: w }),
      element('c:h', { val: h }),
    ]),
  ])

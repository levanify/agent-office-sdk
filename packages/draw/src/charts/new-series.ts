import { each, type NonEmpty } from '@office/core'
import { element, type Element } from '@office/ooxml'
import { valueOf } from './assembled.ts'
import { kindRules, type Drawn } from './chart-rules.data.ts'
import { isStock } from './chart-spec.ts'
import type { Dots, Group, GroupKind, Labels, Line, Rows, Stack } from './chart-spec.ts'
import {
  clusterSpacing,
  filled,
  noMarker,
  plainLabels,
  seriesColour,
  seriesKept,
  seriesLook,
  quiet,
  withFormat,
} from './defaults.ts'
import { asColourElement, dotMarker } from './convert-series.ts'
import { withFill, withLine, words, type Colour } from './looks.ts'
import { type NewDots, type NewSeries } from './new-data.ts'

const stockParts = (withBodies: boolean): readonly Element[] => {
  const line = { colour: quiet, width: 1 },
    bar = (fill: Colour): readonly Element[] => [withLine(withFill(undefined, fill), line)],
    wicks = element('c:hiLowLines', {}, [withLine(undefined, line)])
  return !withBodies
    ? [wicks]
    : [
        wicks,
        element('c:upDownBars', {}, [
          element('c:gapWidth', { val: 150 }),
          element('c:upBars', {}, bar({ theme: 'light1' })),
          element('c:downBars', {}, bar(quiet)),
        ]),
      ]
}
export const closeMarked = (series: NonEmpty<Line>): NonEmpty<Line> => {
  const close = series.at(-1)
  return each(series, (s) =>
    s === close && valueOf(s.marker, 'c:symbol') === 'none' ? { ...s, marker: closeMark() } : s,
  )
}
const closeMark = (): Element =>
  element('c:marker', {}, [element('c:symbol', { val: 'dash' }), element('c:size', { val: 9 }), filled(quiet)])

export const newGroup = (kind: GroupKind, stack: Stack, on: 'first' | 'second', series: NonEmpty<Line>): Group => ({
  kind,
  stack,
  on,
  varied: false,
  series: kind === 'high_low_close' ? closeMarked(series) : series,
  kept: isStock(kind)
    ? stockParts(kind === 'candlestick')
    : kind === 'line'
      ? [element('c:marker', { val: 1 })]
      : kind === 'radar' || kind === 'filled_radar'
        ? [element('c:radarStyle', { val: kind === 'radar' ? 'marker' : 'filled' })]
        : [],
  ...(kind === 'column' || kind === 'bar'
    ? stack === 'none' && series.length > 1
      ? clusterSpacing
      : { gap: 50, overlap: stack === 'none' ? 0 : 100 }
    : {}),
})
export function newLine(s: NewSeries, number: number, drawn: Drawn, labels?: Labels): Line {
  return {
    number,
    name: s.name,
    values: withFormat(s.values),
    look: seriesLook(drawn, number),
    marker: kindRules[drawn].stroked ? noMarker() : undefined,
    smooth: false,
    points: [],
    labels,
    kept: seriesKept(drawn),
  }
}
export function newDots(s: NewDots, number: number, sized: boolean, size: number): Dots {
  const labels =
    s.texts === undefined
      ? undefined
      : plainLabels('right', {
          shows: [],
          cells: s.texts,
          words: words({ size, colour: { theme: 'dark1', lighter: 0.35 } }),
        })
  const look = sized
    ? withLine(withFill(undefined, { ...seriesColour(number), lighter: 0.2 }), {
        colour: { theme: 'light1' },
        width: 0.75,
      })
    : seriesLook('dots', number)
  return {
    number,
    name: s.name,
    keys: s.keys ?? s.y.values.map((_, i) => i),
    x: withFormat(s.x),
    y: withFormat(s.y),
    size: s.size === undefined ? undefined : withFormat(s.size),
    look,
    marker: sized ? undefined : dotMarker(asColourElement(seriesColour(number))),
    smooth: false,
    points: [],
    labels,
    kept: sized ? [...seriesKept('bubble'), element('c:bubble3D', { val: 0 })] : [],
  }
}

const spread = (lines: readonly Line[]): number => {
  const all = lines.flatMap((l) => l.values.values.filter((v) => typeof v === 'number'))
  return (
    all.reduce((a, b) => Math.max(a, b), -Infinity) -
    Math.min(
      0,
      all.reduce((a, b) => Math.min(a, b), Infinity),
    )
  )
}
export function endNames(lines: NonEmpty<Line>, rows: Rows, size: number): NonEmpty<Line> | undefined {
  const last = rows.keys.at(-1),
    ends = lines.map((l) => l.values.values.at(-1)),
    range = spread(lines)
  if (
    lines.length < 2 ||
    lines.length > 4 ||
    last === undefined ||
    rows.keys.length < 2 ||
    lines.some((l) => l.name === undefined || l.name.text.length > 24) ||
    !ends.every((v) => typeof v === 'number')
  )
    return undefined
  const sorted = ends.filter((v) => typeof v === 'number').sort((a, b) => a - b)
  if (sorted.slice(1).some((v, i) => v - (sorted[i] ?? 0) < range * 0.07)) return undefined
  return each(lines, (l) => ({
    ...l,
    labels: { ...plainLabels('right', { shows: [] }), points: [{ key: last, parts: namedEnd(size, l.number) }] },
  }))
}
const namedEnd = (size: number, number: number): readonly Element[] => [
  element('c:spPr', {}, [element('a:noFill'), element('a:ln', {}, [element('a:noFill')])]),
  words({ size, bold: true, colour: seriesColour(number) }),
  element('c:dLblPos', { val: 'r' }),
  ...['c:showLegendKey', 'c:showVal', 'c:showCatName', 'c:showSerName', 'c:showPercent', 'c:showBubbleSize'].map(
    (name) => element(name, { val: name === 'c:showSerName' ? 1 : 0 }),
  ),
]

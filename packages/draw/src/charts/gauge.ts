import { each, isRefusal, refuse, some, type NonEmpty, type Refusal } from '@office/core'
import { element, type Element } from '@office/ooxml'
import { value as valued, valueOf } from './assembled.ts'
import type { SeriesLook } from './change-series-look.ts'
import type { Chart, Wrong } from './chart.ts'
import type { ChartSpec, Data, Labels, Legend, Line, PointStyle, Rows } from './chart-spec.ts'
import { faint, legendAt, plainLabels, quiet, seriesColour, unseen, type House } from './defaults.ts'
import { settled } from './derived.ts'
import { countFrom, type Counter } from './finance-chart.ts'
import { dialStart, gaugeNames, gaugeValues, hasBands, isBand, type Gauge, type GaugePart } from './gauge-values.ts'
import { withFill, withLine, withWords, words, type Colour } from './looks.ts'

export interface GaugeBefore {
  readonly lines: readonly Line[]
  readonly keys: readonly number[]
}
interface GaugeRings {
  readonly finance: Gauge
  readonly series: NonEmpty<Line>
}
const slice = (colour: Colour): Element =>
  withLine(withFill(undefined, colour), { colour: { theme: 'light1' }, width: 1 })
const hidden = (key: number): PointStyle => ({ key, parts: [unseen()] })

export function gaugeRings(
  given: Data,
  rows: Rows,
  size: number,
  counter: Counter,
  before: GaugeBefore,
  old?: Gauge,
): GaugeRings {
  const made = gaugeValues(given),
    { keys } = rows,
    banded = hasBands(keys.length)
  const number = (part: GaugePart): number => {
      const has = old?.parts[part] ?? -1
      return part === 'bands' && !banded ? -1 : has >= 0 ? has : counter.take()
    },
    parts = { text: number('text'), limits: number('limits'), bands: number('bands'), value: number('value') }
  const oldLine = (part: GaugePart): Line | undefined =>
      old === undefined ? undefined : before.lines.find((l) => l.number === old.parts[part]),
    painted = (part: 'bands' | 'value', from: number | undefined, key: number, colour: Colour): PointStyle => {
      const style = oldLine(part)?.points.find((p) => p.key === from)
      return style === undefined ? { key, parts: [slice(colour)] } : { key, parts: style.parts }
    }
  const ring = (part: GaugePart, points: readonly PointStyle[], labels?: Labels): Line => ({
      number: parts[part],
      name: { text: gaugeNames[part] },
      look: unseen(),
      values: { values: made.parts[part], format: part === 'bands' || part === 'value' ? given.format : undefined },
      smooth: false,
      points,
      labels,
      kept: [],
    }),
    written = (part: 'text' | 'limits', look: Element): Labels => ({
      ...(oldLine(part)?.labels ?? plainLabels(undefined, { shows: [], words: look })),
      cells: { texts: made.texts[part] },
    })
  const bands = keys.map((key, row): PointStyle => {
      const from = isBand(before.keys.indexOf(key), before.keys.length) ? key : undefined
      return isBand(row, keys.length) ? painted('bands', from, key, seriesColour(row)) : hidden(key)
    }),
    arc = keys.map((key, row): PointStyle =>
      row > 1 ? hidden(key) : painted('value', before.keys[row], key, row === 0 ? seriesColour(0) : faint),
    )
  return {
    finance: { kind: 'gauge', dial: given, parts, leftOut: old?.leftOut },
    series: [
      ring(
        'text',
        bands,
        written('text', words({ size: Math.round(size * 2.2), bold: true, colour: { theme: 'dark1' } })),
      ),
      ring('limits', keys.map(hidden), written('limits', words({ size, colour: quiet }))),
      ...(banded ? [ring('bands', bands)] : []),
      ring('value', arc),
    ],
  }
}

const entryAt = (e: Element): number => Number(valueOf(e, 'c:idx'))
export const gaugeLegend = (legend: Legend, rows: number): Legend => ({
  ...legend,
  leftOut: [],
  kept: [
    ...legend.kept.filter((e) => e.name !== 'c:legendEntry' || isBand(entryAt(e), rows)),
    ...[0, rows - 1].map((row) => element('c:legendEntry', {}, [valued('c:idx', row), valued('c:delete', true)])),
  ],
})
function legendAfter({ legend, plot }: ChartSpec, rows: number, size: number): Legend | undefined {
  const had = plot.kind !== 'dots' && hasBands(plot.rows.keys.length)
  const next = legend ?? (had ? undefined : { ...legendAt('bottom'), words: words({ size }) })
  return !hasBands(rows) || next === undefined ? undefined : gaugeLegend(next, rows)
}

export function gaugeAgain(before: ChartSpec, finance: Gauge, rows: Rows, house: House): Chart | Refusal<Wrong> {
  const { plot } = before,
    size = house.size - 1
  if (plot.kind !== 'rings') return refuse('not_that_kind', 'A gauge is drawn on a ring')
  const counter = countFrom(before.nextSeries),
    old = { lines: plot.series, keys: plot.rows.keys },
    made = gaugeRings(finance.dial, rows, size, counter, old, finance)
  return settled({
    ...before,
    nextSeries: counter.next(),
    finance: made.finance,
    legend: legendAfter(before, rows.keys.length, size),
    plot: { ...plot, rows, series: made.series, turned: dialStart, pin: undefined, varied: true },
  })
}

const partsSay = 'On a gauge, colour the value or a band, and style the words of the text or the limits'
export function withGaugeLook(
  { spec }: Chart,
  finance: Gauge,
  number: number,
  change: SeriesLook,
  house: House,
): Chart | Refusal<Wrong> {
  const { plot } = spec,
    { colour, points = [], labels, ...others } = change,
    wrong = (): Refusal<Wrong> => refuse('not_that_kind', partsSay)
  if (plot.kind !== 'rings' || Object.values(others).some((v) => v !== undefined)) return wrong()
  const { keys } = plot.rows,
    said = number === finance.parts.text || number === finance.parts.limits,
    paints = number === finance.parts.value ? keys.slice(0, 2) : number === finance.parts.bands ? keys.slice(1, -1) : []
  if (labels !== undefined) {
    const { words: look, ...more } = labels ?? { words: undefined }
    if (!said || look === undefined || Object.values(more).some((v) => v !== undefined)) return wrong()
  }
  if (colour !== undefined && number !== finance.parts.value) return wrong()
  if (points.some((p) => !paints.includes(p.key) || p.label !== undefined || p.apart !== undefined)) return wrong()
  const [first] = keys,
    asked = [...(colour === undefined || first === undefined ? [] : [{ key: first, colour }]), ...points]
  const series = each(plot.series, (line): Line => {
    if (line.number !== number) return line
    const styles = asked.reduce<readonly PointStyle[]>((list, p) => {
      const old = list.find((x) => x.key === p.key),
        rest = list.filter((x) => x !== old),
        look = old?.parts.find((e) => e.name === 'c:spPr')
      if (p.colour === undefined) return list
      return p.colour === null
        ? rest
        : [
            ...rest,
            {
              key: p.key,
              parts: [
                ...(old?.parts.filter((e) => e !== look) ?? []),
                look === undefined ? slice(p.colour) : withFill(look, p.colour),
              ],
            },
          ]
    }, line.points)
    return {
      ...line,
      points: styles,
      labels:
        line.labels === undefined || labels === undefined || labels === null || labels.words === undefined
          ? line.labels
          : { ...line.labels, words: withWords(line.labels.words, labels.words) },
    }
  })
  return gaugeAgain({ ...spec, plot: { ...plot, series } }, finance, plot.rows, house)
}
export function withGaugeColours(
  chart: Chart,
  finance: Gauge,
  [arc, ...bands]: readonly Colour[],
  house: House,
): Chart | Refusal<Wrong> {
  const { plot } = chart.spec,
    keys = plot.kind === 'dots' ? [] : plot.rows.keys.slice(1, -1),
    points = some(keys.flatMap((key, i) => (bands[i] === undefined ? [] : [{ key, colour: bands[i] }]))),
    next = arc === undefined ? chart : withGaugeLook(chart, finance, finance.parts.value, { colour: arc }, house)
  return isRefusal(next) || points === undefined || finance.parts.bands < 0
    ? next
    : withGaugeLook(next, finance, finance.parts.bands, { points }, house)
}

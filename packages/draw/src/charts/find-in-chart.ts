import { refuse, type Refusal } from '@office/core'
import { seriesOf, type Chart, type Wrong } from './chart.ts'
import type { ChartSpec, Dots, Line, RowLabels } from './chart-spec.ts'
import { derivedNumbers } from './derived.ts'
import { labelTextsOf, withHeadings } from './formats-of-values.ts'

const plain = (text: string): string => text.trim().toLowerCase()
export const shownSeries = (spec: ChartSpec): readonly (Line | Dots)[] => {
  const straight = new Set(spec.straights.map((s) => s.series)), total = spec.finance?.kind === 'stacked_totals' ? spec.finance.total : -1, derived = derivedNumbers(spec)
  const all = seriesOf(spec).filter((s) => !derived.has(s.number) || straight.has(s.number) || s.number === total)
  return all.length === 0 ? seriesOf(spec) : all
}
export const nameOf = (s: Line | Dots, at: number): string => (s.name === undefined || s.name.text === '' ? `Series ${at + 1}` : s.name.text)
export function seriesNamed(chart: Chart, wanted: string | number): Line | Dots | Refusal<Wrong> {
  const shown = shownSeries(chart.spec), all = seriesOf(chart.spec)
  if (typeof wanted === 'number') return shown[wanted - 1] ?? refuse('invalid', `There is no series ${wanted}. This chart has ${shown.length}`)
  const same = shown.filter((s, i) => plain(nameOf(s, i)) === plain(wanted)), hidden = all.filter((s) => s.name !== undefined && plain(s.name.text) === plain(wanted)), found = same.length > 0 ? same : hidden, [first] = found
  if (first !== undefined && found.length === 1) return first
  return refuse('invalid', first === undefined ? `There is no series "${wanted}". The series are: ${shown.map(nameOf).join(', ')}` : `${found.length} series are called "${wanted}". Give its number instead: ${shown.map((s, i) => `${i + 1} ${nameOf(s, i)}`).join(', ')}`)
}
const none: ReadonlySet<number> = new Set()
export function keyNamed(all: readonly number[], labels: RowLabels, wanted: string | number, hidden = none): number | Refusal<Wrong> {
  if (typeof wanted === 'number') {
    let count = 0
    for (const key of all) {
      if (hidden.has(key)) continue
      count++
      if (count === wanted) return key
    }
    return refuse('invalid', `There is no point ${wanted}. This series has ${count} visible points. Give a label as text`)
  }
  const places = all.flatMap((key, i) => (hidden.has(key) ? [] : [i]))
  const headed = withHeadings(labels, 'identity'), text = plain(wanted), found = all.filter((key, i) => !hidden.has(key) && (plain(labelTextsOf(headed, i, false)) === text || plain(String(labels.levels[0]?.[i] ?? '')) === text)), [first] = found
  if (first !== undefined && found.length === 1) return first
  return refuse('invalid', found.length > 1 ? `${found.length} rows are called "${wanted}". Give the number of the row instead, such as 3` : `There is no row "${wanted}". This chart has ${places.length} rows: ${places.slice(0, 12).map((place, i) => [labelTextsOf(headed, place, false), String(i + 1)].find((t) => t !== '')).join(', ')}`)
}
export function pointNamed(chart: Chart, series: Line | Dots, wanted: string | number, hidden = none): number | Refusal<Wrong> {
  const { plot } = chart.spec
  if (plot.kind !== 'dots') return keyNamed(plot.rows.keys, plot.rows.labels, wanted, hidden)
  if (!('keys' in series)) return refuse('invalid', 'That series is not in the chart')
  return keyNamed(series.keys, series.labels?.cells === undefined ? { kind: 'numbers', levels: [series.x.values] } : { kind: 'text', levels: [series.labels.cells.texts] }, wanted, hidden)
}

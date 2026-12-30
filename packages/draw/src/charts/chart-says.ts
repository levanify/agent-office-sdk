import { roundsNumber } from '../locale/number-format.ts'
import { analysisOf } from './series-analysis.ts'
import { axisNotes, missingNotes } from './axis-says.ts'
import { leftOutOnLog } from './change-axis.ts'
import type { Chart } from './chart.ts'
import { barSpacing, percentageBase } from './chart-scales.ts'
import { clustered, drawnAs } from './chart.ts'
import type { ChartSpec, Dots, Line } from './chart-spec.ts'
import { clusterSpacing } from './defaults.ts'
import { derivedNumbers, givenLines } from './derived.ts'
import { bridgeValues, givenTo, type BridgeValues } from './finance-data.ts'
import { gaugeFault, gaugeValues } from './gauge-values.ts'
import { nameOf, shownSeries } from './find-in-chart.ts'
import { formatAt, labelTextsOf, shown, shownAt, withHeadings } from './formats-of-values.ts'
import { growthFrom } from './growth-arrow.ts'

export interface ChartSays {
  readonly kind: string
  readonly title: string
  readonly columns: readonly string[]
  readonly rows: readonly (readonly string[])[]
  readonly more: number
  readonly notes: readonly string[]
}
const mostRows = 200
const words = (spec: ChartSpec): string => {
  const { plot, finance } = spec
  if (spec.pareto !== undefined) return 'Pareto'
  if (finance !== undefined) return finance.kind.replaceAll('_', ' ')
  return plot.kind === 'dots'
    ? plot.sized
      ? 'bubble'
      : 'scatter'
    : plot.kind === 'rings'
      ? 'doughnut'
      : plot.kind === 'pie'
        ? 'pie'
        : plot.kind === 'blocks'
          ? plot.drawn
          : [
              ...new Set(
                plot.groups.map((g) =>
                  g.stack === 'percent'
                    ? `100% ${drawnAs(g)}`
                    : g.stack === 'stacked' && g.kind !== 'column' && g.kind !== 'bar'
                      ? `stacked ${g.kind}`
                      : drawnAs(g).replaceAll('_', ' '),
                ),
              ),
            ].join(' and ')
}
const told = (s: Line | Dots, i: number, from1904: boolean): string => {
  const data = 'keys' in s ? s.y : s.values
  return (data.values[i] ?? null) === null ? 'missing' : shownAt(data, i, from1904)
}

const orMissing = (text: string): string => (text === '' ? 'missing' : text)
function notesOn(
  chart: Chart,
  parts: ReadonlySet<number>,
  original: boolean,
  bridge?: BridgeValues,
): readonly string[] {
  const { spec } = chart,
    { plot, finance } = spec,
    notes: string[] = [],
    keys = plot.kind === 'dots' ? [] : plot.rows.keys,
    list = shownSeries(spec).filter((s) => !parts.has(s.number)),
    name = (row: number): string =>
      plot.kind === 'dots' || plot.rows.labels.kind === 'none'
        ? String(row + 1)
        : labelTextsOf(plot.rows.labels, row, spec.from1904)
  for (const [index, series] of list.entries()) {
    if ('lineBlanks' in series && series.lineBlanks !== undefined)
      notes.push(`${nameOf(series, index)} · ${series.lineBlanks === 'gap' ? 'leave gaps' : 'join across gaps'}`)
    const { fits, errors } = analysisOf(series.kept, 'keys' in series ? series.keys.length : keys.length)
    const amounts = !errors
      ? ''
      : 'fixed' in errors
        ? String(errors.fixed)
        : 'percent' in errors
          ? String(errors.percent) + '%'
          : 'paired amounts'
    if (fits.length > 0 || errors)
      notes.push(
        [
          nameOf(series, index),
          ...fits.map((fit) => `${fit.replace('_', ' ')}${fit === 'moving_average' ? '' : ' fit'}`),
          ...(errors ? ['error bars ' + amounts] : []),
        ].join(' · '),
      )
  }
  if (plot.kind === 'axes') {
    const base = percentageBase(plot)?.target
    if (base !== undefined) notes.push(`100% on the value axis represents ${base}`)
    if (spec.alignClusterLabels === true && plot.groups.some(clustered))
      notes.push('Outside labels align by cluster · Office positions them individually')
    for (const group of plot.groups) {
      if (original || !clustered(group)) continue
      const { gap, overlap } = barSpacing(group)
      if (gap === clusterSpacing.gap && overlap === clusterSpacing.overlap) continue
      notes.push(`Clustered ${group.kind}s on the ${group.on} axis · gap ${gap}% · overlap ${overlap}%`)
    }
  }
  const below = leftOutOnLog(chart)
  notes.push(...missingNotes(spec, list), ...axisNotes(spec))
  if (below > 0)
    notes.push(`${below} ${below === 1 ? 'point is' : 'points are'} zero or less, and cannot be shown on a log scale`)
  if (plot.kind === 'rings' && plot.hole === 0) notes.push('Closed centre · Office shows a 1% hole')
  if (plot.kind === 'pie' && plot.notShown.length > 0)
    notes.push(
      `A pie shows one series. ${plot.notShown.length} more ${plot.notShown.length === 1 ? 'is' : 'are'} kept and not shown`,
    )
  if (plot.kind === 'axes' && plot.second !== undefined)
    notes.push(
      `On the second axis: ${shownSeries(spec)
        .flatMap((s, i) =>
          plot.groups.some((g) => g.on === 'second' && g.series.some((x) => x.number === s.number))
            ? [nameOf(s, i)]
            : [],
        )
        .join(', ')}`,
    )
  if (finance?.kind === 'bridge' && bridge !== undefined) {
    const { opening } = bridge
    if (opening === 'missing')
      notes.push(
        `The opening total "${name(0)}" is missing. Enter an opening amount or a later numeric total to calculate it.`,
      )
    else if (opening === 'blocked')
      notes.push(
        `The opening total "${name(0)}" cannot be calculated. Check the steps before the first numeric total for errors.`,
      )
    else if (opening.anchor !== undefined)
      notes.push(
        `The opening total "${name(0)}" is calculated from "${name(opening.anchor)}" in row ${opening.anchor + 1}. The source cell is blank.`,
      )
    for (const [i, value] of bridge.parts.total.entries()) {
      if (i > 0 && finance.steps.values[i] === null && typeof value === 'number')
        notes.push(`The total "${name(i)}" is calculated from the other bars. The source cell is blank.`)
    }
    for (const { row, says, adds } of bridge.misses) {
      const format = formatAt(finance.steps, row) ?? 'General',
        balance = shown(adds, format, spec.from1904)
      const location = original ? '' : ` in row ${row + 1}`
      const advice = original
        ? ''
        : `. Clear the value in row ${row + 1} and keep it marked as a total to use ${balance}.`
      notes.push(
        `The total "${name(row)}"${location} says ${shown(says, format, spec.from1904)}, but the steps before it add up to ${balance}${advice}`,
      )
    }
  }
  if (finance?.kind === 'gauge') {
    const { dial } = finance,
      { outside } = gaugeValues(dial),
      fault = gaugeFault(dial)
    if (fault !== undefined) notes.push(`The gauge draws nothing. ${fault.message}`)
    if (outside !== undefined)
      notes.push(
        `The value ${shownAt(dial, 0, spec.from1904)} is outside the limits, so the indicator stops at the ${outside}`,
      )
  }
  if (finance?.kind === 'growth') {
    const ends = growthFrom(spec, finance)
    notes.push(
      ends === undefined
        ? 'The growth arrow is left out, because it needs two numbers above zero'
        : `Growth from ${name(keys.indexOf(finance.fromRow))} to ${name(keys.indexOf(finance.toRow))}: ${(ends.rate * 100).toFixed(1)}% a year`,
    )
  }
  return notes
}
export function chartSays(chart: Chart, { original = false }: { readonly original?: boolean } = {}): ChartSays {
  const { spec } = chart,
    { plot, finance } = spec,
    title = spec.title?.text ?? '',
    about = { kind: words(spec), title }
  if (plot.kind === 'dots') {
    const rows = plot.series.flatMap((s, n) =>
      s.keys.map((_, i) => [
        nameOf(s, n),
        s.labels?.cells?.texts[i] ?? '',
        orMissing(shownAt(s.x, i, spec.from1904)),
        told(s, i, spec.from1904),
        ...(plot.sized ? [orMissing(s.size === undefined ? '' : shownAt(s.size, i, spec.from1904))] : []),
      ]),
    )
    return {
      ...about,
      columns: ['Series', 'Label', 'x', 'y', ...(plot.sized ? ['Size'] : [])],
      rows: rows.slice(0, mostRows),
      more: Math.max(0, rows.length - mostRows),
      notes: notesOn(chart, new Set(), original),
    }
  }
  const { keys } = plot.rows,
    labels = withHeadings(plot.rows.labels, 'display'),
    label = (i: number): string => {
      return labels.kind === 'none' ? String(i + 1) : labelTextsOf(labels, i, spec.from1904)
    }
  const bridge =
    finance?.kind === 'bridge'
      ? bridgeValues(finance.steps, new Set(finance.totals.map((key) => keys.indexOf(key))))
      : undefined
  const given = givenTo(finance),
    own =
      bridge === undefined
        ? given
        : given?.map(({ name, data }) => ({
            name,
            data: { ...data, values: data.values.map((value, row) => value ?? bridge.parts.total[row] ?? null) },
          })),
    hidden = own === undefined ? new Set<number>() : derivedNumbers(spec)
  const list = shownSeries(spec),
    columns =
      own === undefined
        ? list.map((s, i) => nameOf(s, i))
        : [...own.map((o) => o.name), ...(finance?.kind === 'bridge' ? ['Is a total'] : [])],
    cell = (i: number): readonly string[] =>
      own === undefined
        ? list.map((s) => told(s, i, spec.from1904))
        : [
            ...own.map(({ data }) => {
              return (data.values[i] ?? null) === null ? 'missing' : shownAt(data, i, spec.from1904)
            }),
            ...(finance?.kind === 'bridge' ? [finance.totals.includes(keys[i] ?? -1) ? 'yes' : ''] : []),
          ]
  return {
    ...about,
    columns: ['Label', ...columns],
    rows: keys.slice(0, mostRows).map((_, i) => [label(i), ...cell(i)]),
    more: Math.max(0, keys.length - mostRows),
    notes: notesOn(chart, hidden, original, bridge),
  }
}

function roundedAt(data: Line['values'], i: number): boolean {
  const value = data.values[i]
  return typeof value === 'number' && roundsNumber(value, formatAt(data, i) ?? 'General')
}
function inputSeries(spec: ChartSpec) {
  const own = givenTo(spec.finance)
  if (own !== undefined) return own
  const lines = givenLines(spec)
  return (spec.pareto === undefined ? lines : lines.slice(0, 1)).map((s, n) => ({ name: nameOf(s, n), data: s.values }))
}

export function hasRoundedInput({ spec }: Chart): boolean {
  const { plot } = spec
  if (plot.kind !== 'dots')
    return inputSeries(spec).some(({ data }) => data.values.slice(0, mostRows).some((_, i) => roundedAt(data, i)))
  let left = mostRows
  for (const s of plot.series) {
    for (let i = 0; i < s.keys.length; i++) {
      if (left-- <= 0) return false
      if (roundedAt(s.x, i) || roundedAt(s.y, i) || (s.size !== undefined && roundedAt(s.size, i))) return true
    }
  }
  return false
}

export function chartInputs({ spec }: Chart): string {
  const { plot, finance } = spec
  const source = 'chart'
  if (plot.kind === 'dots')
    return JSON.stringify({
      source,
      series: plot.series.map((s, n) => ({
        name: nameOf(s, n),
        x: s.x.values,
        y: s.y.values,
        size: s.size?.values,
        texts: s.labels?.cells?.texts,
      })),
    })
  const { labels, keys } = plot.rows
  return JSON.stringify({
    source,
    labels: labels.levels[0] ?? null,
    ...(labels.levels.length > 1 ? { levels: labels.levels, outerLabels: labels.levels.slice(1).reverse() } : {}),
    series: inputSeries(spec).map(({ name, data }) => ({ name, values: data.values })),
    totals:
      finance?.kind === 'bridge' ? keys.flatMap((key, i) => (finance.totals.includes(key) ? [i + 1] : [])) : undefined,
  })
}

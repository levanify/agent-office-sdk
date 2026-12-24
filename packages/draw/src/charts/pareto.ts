import { refuse, type Refusal } from '@office/core'
import { makeChart, type Chart, type Wrong } from './chart.ts'
import type { Pareto } from './chart-spec.ts'
import type { NewData, NewTable } from './new-data.ts'
import { newGroup, newLine } from './new-series.ts'

export function rankedCategories(data: NewData, settings: Pareto): NewTable | Refusal<'invalid'> {
  const first = data.kind === 'table' ? data.series[0] : undefined,
    labels = data.kind === 'table' ? data.labels.levels[0] : undefined
  if (
    data.kind !== 'table' ||
    first === undefined ||
    labels === undefined ||
    data.series.length !== 1 ||
    labels.length !== first.values.values.length ||
    data.labels.kind === 'levels'
  )
    return refuse('invalid', 'Provide one named value series and a category per value')
  const seen = new Set<string>(),
    records: { readonly label: string; readonly count: number }[] = []
  for (const [i, raw] of labels.entries()) {
    const label = String(raw ?? '').trim(),
      count = first.values.values[i]
    if (label === '' || seen.has(label)) return refuse('invalid', 'Pareto categories need distinct nonempty names')
    if (typeof count !== 'number' || count < 0 || !Number.isFinite(count))
      return refuse('invalid', 'Give a nonnegative amount for each Pareto category')
    seen.add(label)
    records.push({ label, count })
  }
  records.sort((a, b) => b.count - a.count)
  const largest = records[0]?.count ?? 0
  if (largest === 0) return refuse('invalid', 'At least one Pareto category needs a positive amount')
  const raw = records.reduce((sum, item) => sum + item.count, 0),
    scale = Number.isFinite(raw) ? 1 : largest
  const total = scale === 1 ? raw : records.reduce((sum, item) => sum + item.count / scale, 0)
  let running = 0
  const shares = records.map((item) => {
    running += item.count / scale
    return running / total
  })
  const series = [
    {
      name: { text: first.name?.text ?? 'Amount' },
      values: { format: first.values.format, values: records.map((r) => r.count) },
    },
    { name: { text: 'Cumulative share' }, values: { format: '0.0%', values: shares } },
  ]
  const threshold = settings.threshold
  if (threshold !== undefined)
    series.push({ name: { text: 'Threshold' }, values: { format: '0.0%', values: records.map(() => threshold) } })
  return { kind: 'table', labels: { kind: 'text', levels: [records.map((r) => r.label)] }, series }
}

export function paretoAxes(chart: Chart, pareto: Pareto): Chart | Refusal<Wrong> {
  const { spec } = chart,
    { plot } = spec
  if (plot.kind !== 'axes' || plot.second === undefined) return refuse('invalid', 'Use a combination chart for Pareto')
  const [bars, percent, goal] = plot.groups.flatMap((g) => g.series)
  if (bars === undefined || percent === undefined) return refuse('invalid', 'Pareto needs a column and a line')
  const line = newLine(percent, percent.number, 'line')
  const secondary = newGroup('line', 'none', 'second', goal === undefined ? [line] : [line, goal])
  const second = { ...plot.second, y: { ...plot.second.y, least: 0, most: 1 } }
  return makeChart({
    ...spec,
    pareto,
    plot: { ...plot, second, groups: [newGroup('column', 'none', 'first', [bars]), secondary] },
  })
}

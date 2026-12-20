import { isRefusal } from '@office/core'
import { expect, it } from 'vitest'
import { ChartShelf, shelfContext } from '../changing/chart-shelf.ts'
import { addChart } from '../edits/chart/add-chart.ts'
import { openChart } from './chart-files.ts'
import { chartSays } from './chart-says.ts'
import { distributionOf, type SampleOptions } from './distribution.ts'

function report(values: readonly unknown[], options: SampleOptions = {}) {
  const result = distributionOf(values, options)
  if (isRefusal(result)) throw new Error(result.refused)
  return result
}

it('H14 counts upper endpoints once, separates overflow and sorts cumulative counts stably', () => {
  const r = report([-5, null, 1, 1, 0, 3, 7, 4, 0, -1], { bins: [0, 1, 4] })
  expect(r.bins.map((b) => b.count)).toEqual([4, 2, 2, 1])
  expect(r.pareto.map((b) => b.share)).toEqual([4 / 9, 6 / 9, 8 / 9, 1])
  expect(r.pareto.map((b) => b.upper)).toEqual([0, 1, 4, undefined])
  expect(r.count).toBe(9)
  expect(r.ignored).toBe(1)
  expect(report([2, 2, 2]).bins.map((b) => b.count)).toEqual([3])
  expect(report([0, 1, 2, 3, 4], { bins: 2 }).bins.map((b) => b.count)).toEqual([3, 2])
})

it('H14 separates whiskers from outliers and distinguishes the median inclusion policies', () => {
  const sample = [100, 3, 1, 4, 2, 5, 6]
  expect(report(sample, { median: 'exclude' }).box).toEqual({ low: 1, q1: 2, median: 4, q3: 6, high: 6, outliers: [100] })
  expect(report(sample, { median: 'include' }).box).toEqual({ low: 1, q1: 2.5, median: 4, q3: 5.5, high: 6, outliers: [100] })
  expect(report([9]).box).toEqual({ low: 9, q1: 9, median: 9, q3: 9, high: 9, outliers: [] })
  expect(report([-9e307, -9e307, 9e307, 9e307]).box.median).toBe(0)
  expect(distributionOf([null, '5'])).toHaveProperty('refused', 'no_numbers')
  for (const bins of [0, 1.25, [], [1, 1], [2, 1], [Number.NaN]]) expect(distributionOf([1], { bins })).toHaveProperty('refused', 'invalid')
})

it('H14 counts sparse unsorted samples like an independent interval scan', () => {
  for (let n = 1; n <= 80; n++) {
    const values = Array.from({ length: n }, (_, i) => i % 4 === 3 ? null : i * 31 % 19 - 10)
    const r = report(values, { bins: [-5, -2, 0, 6] })
    for (const { lower, upper, count } of r.bins) expect(count).toBe(values.filter((v) => v !== null && (lower === undefined || v > lower) && (upper === undefined || v <= upper)).length)
  }
})

it('H14 writes native editable frequency and Pareto summaries to a slide and reopens their data', () => {
  for (const kind of ['column', 'combo']) {
    const shelf = new ChartShelf('deck'), data = { series: [{ values: [5, 1, 2, 6, 3, 0, 0, 0, 0, 6, 6, 6] }] }
    const add = addChart.prepare(shelf, { on: 'page', kind, snapshotBins: [0, 3], data }, shelfContext())
    if (isRefusal(add)) throw new Error(add.message)
    add.run(shelf)
    const files = shelf.charts.files(shelf.names[0] ?? ''), opened = files === undefined ? undefined : openChart(files)
    if (opened?.kind !== 'editable') throw new Error('Missing summary')
    const read = chartSays(opened.chart)
    if (kind === 'column' && opened.chart.spec.plot.kind === 'axes') expect(opened.chart.spec.plot.groups[0].gap).toBe(0)
    expect(read.rows.map((r) => r[1])).toEqual(kind === 'column' ? ['4', '3', '5'] : ['5', '4', '3'])
    if (kind === 'combo') expect(read.rows.map((r) => r[2])).toEqual(['41.7%', '75.0%', '100.0%'])
  }
})

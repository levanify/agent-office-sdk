import { isRefusal } from '@office/core'
import { expect, it } from 'vitest'
import { ChartShelf, shelfContext } from '../changing/chart-shelf.ts'
import { addChart } from '../edits/chart/add-chart.ts'
import { setChartData } from '../edits/chart/set-chart-data.ts'
import { setSeries } from '../edits/chart/set-series.ts'
import { openChart } from './chart-files.ts'
import { chartSays } from './chart-says.ts'

const source = (values: readonly number[], labels: readonly string[] = ['A', 'B', 'C']) => ({ labels, series: [{ name: 'Cases', values }] })
function create(shelf: ChartShelf, data: unknown, pareto: object = {}) {
  return addChart.prepare(shelf, { on: 'page', kind: 'combo', data, pareto }, shelfContext())
}
function reopened(shelf: ChartShelf) {
  const files = shelf.charts.files(shelf.names[0] ?? ''), read = files === undefined ? undefined : openChart(files)
  if (read?.kind !== 'editable' || read.chart.spec.plot.kind !== 'axes') throw new Error('Expected an editable chart')
  expect(chartSays(read.chart).kind).toBe('Pareto')
  const { groups, rows, second } = read.chart.spec.plot
  return { rows: chartSays(read.chart).rows, bars: groups[0].series[0], keys: rows.keys, axis: second?.y, lines: groups.find((g) => g.on === 'second')?.series }
}
it('H04 H16 ranks categories, preserves their marks after a data edit and keeps a second-axis threshold', () => {
  const shelf = new ChartShelf('deck'), add = create(shelf, source([2, 5, 3]), { threshold: 0.8 })
  if (isRefusal(add)) throw new Error(add.message)
  add.run(shelf)
  const chart = shelf.names[0], first = reopened(shelf)
  expect(first.rows).toEqual([['B', '5', '50.0%', '80.0%'], ['C', '3', '80.0%', '80.0%'], ['A', '2', '100.0%', '80.0%']])
  expect(first.axis).toMatchObject({ least: 0, most: 1 })
  const mark = setSeries.prepare(shelf, { chart, series: 'Cases', points: [{ point: 'A', colour: '#CC5500' }] }, shelfContext())
  if (isRefusal(mark)) throw new Error(mark.message)
  mark.run(shelf)
  const next = setChartData.prepare(shelf, { chart, data: source([6, 2, 2]) }, shelfContext())
  if (isRefusal(next)) throw new Error(next.message)
  next.run(shelf)
  const result = reopened(shelf)
  expect(result.rows).toEqual([['A', '6', '60.0%', '80.0%'], ['B', '2', '80.0%', '80.0%'], ['C', '2', '100.0%', '80.0%']])
  expect(result.bars.points.map((point) => point.key)).toEqual([result.keys[0]])
  expect(result.lines).toHaveLength(2)
})
it('H14 stops invalid Pareto weights and duplicate categories and handles totals outside the numeric range', () => {
  for (const data of [source([1, -1, 2]), source([0, 0, 0]), source([2, 3, 4], ['A', 'B', 'A'])]) expect(create(new ChartShelf(), data)).toHaveProperty('refused')
  const shelf = new ChartShelf('deck'), add = create(shelf, source([1e308, 1e308, 0]))
  if (isRefusal(add)) throw new Error(add.message)
  add.run(shelf)
  expect(reopened(shelf).lines?.[0]?.values.values).toEqual([0.5, 1, 1])
})

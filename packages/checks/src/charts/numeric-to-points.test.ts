import { expect, it } from 'vitest'
import { linesOf, seriesPoints } from './points-of-series.ts'
import { chartIn, type ChartAtWork } from './uploaded-chart.ts'

const data = {
  labels: [3, 7, 11],
  series: [
    { name: 'Sales', values: [10, 20, 30] },
    { name: 'Costs', values: [5, 8, 18] },
  ],
}
function marked(work: ChartAtWork) {
  const reopened = work.again()
  const chart = reopened.chart(),
    { plot } = chart.spec
  const series = plot.kind === 'dots' ? plot.series : linesOf(chart)
  const packed = reopened.pack()
  const xml = packed.text(packed.paths.find((path) => /charts\/chart[^/]*\.xml$/.test(path)) ?? '') ?? ''
  return {
    ids: series.map((s) => [s.name?.text, s.number]),
    keys: plot.kind === 'dots' ? plot.series.map((s) => s.keys) : series.map(() => plot.rows.keys),
    sales: seriesPoints(chart, 'Sales'),
    costs: seriesPoints(chart, 'Costs'),
    colour: xml.includes('CA1234'),
    label: xml.includes('Check margin'),
  }
}
function switchKinds(work: ChartAtWork) {
  work.run('setSeries', { series: 'Costs', points: [{ point: 2, colour: '#CA1234', label: 'Check margin' }] })
  const before = marked(work)
  expect(before).toMatchObject({ sales: [], costs: ['1 colour label'], colour: true, label: true })
  const action = work.run('setSeries', { series: 'all', kind: 'scatter' })
  const scatter = work.again()
  const plot = scatter.chart().spec.plot
  if (plot.kind !== 'dots') throw new Error('Expected a saved scatter chart')
  expect(plot.series.map((s) => [s.x.values, s.y.values])).toEqual(data.series.map((s) => [data.labels, s.values]))
  expect(marked(work)).toEqual(before)
  scatter.run('setSeries', { series: 'all', kind: 'column' })
  expect(scatter.again().chart().spec.plot.kind).toBe('axes')
  expect(marked(scatter)).toEqual(before)
  expect(action.undo()).toBeUndefined()
  expect(work.again().chart().spec.plot.kind).toBe('axes')
  expect(marked(work)).toEqual(before)
  return work.again().says().rows
}
const original = [
  ['3', '10', '5'],
  ['7', '20', '8'],
  ['11', '30', '18'],
]
it('H05 retains the marked point in an XLSX after converting numeric columns to points and undoing [cap:SH-55]', () => {
  expect(switchKinds(chartIn.sheet({ data }))).toEqual(original)
})
it('H05 retains the marked point in a PPTX after converting numeric columns to points and undoing [cap:SL-32]', () => {
  expect(switchKinds(chartIn.deck({ data }))).toEqual(original)
})
it('H05 retains the marked point in an embedded document chart after converting numeric columns to points and undoing [cap:TC13]', () => {
  expect(switchKinds(chartIn.text({ data }))).toEqual(original)
})

import { chartReply } from '@office/draw'
import { readWorkbook, valueAt } from '@office/sheet'
import { expect, it } from 'vitest'
import { chartIn } from './uploaded-chart.ts'

const labels = ['Opening', 'Price', 'Costs', 'Subtotal', 'Volume', 'Closing']
const make = (values: readonly (number | null)[]) =>
  chartIn.deck({ kind: 'bridge', totals: [1, 4, 6], data: { labels, series: [{ name: 'Step', values }] } })

function converted(kind: string) {
  const work = make([100, 30, -10, null, 15, null])
  const before = work.says()
  const edit = work.run('setSeries', { series: 'all', kind })
  const saved = work.again()
  const { source } = saved.chart().spec
  const { workbook } = saved.files()
  if (source.kind !== 'table' || workbook === undefined) throw Error('Expected an embedded data table')
  const { book } = readWorkbook(workbook, { title: 'Bridge', zone: 'UTC' })
  const cells = valueAt(book, "'" + source.sheet + "'!B2:B7")?.rows.map((row) => row[0])
  expect(edit.undo()).toBeUndefined()
  expect(work.says()).toEqual(before)
  return { labels: saved.says().rows.map((r) => r[0]), values: saved.says().rows.map((r) => r[1]), cells }
}

const expected = {
  labels,
  values: ['100', '30', '-10', '120', '15', '135'],
  cells: [100, 30, -10, 120, 15, 135].map((number) => ({ kind: 'number', number })),
}

it('H02 keeps calculated bridge totals in columns and their workbook [cap:TC05]', () => {
  expect(converted('column')).toEqual(expected)
})

it('H02 keeps calculated bridge totals in bars and their workbook [cap:TC05]', () => {
  expect(converted('bar')).toEqual(expected)
})

it('H02 keeps typed bridge totals and gaps while recovering a blank opening [cap:TC05]', () => {
  const work = make([null, 30, null, 130, -10, 125])
  work.run('setSeries', { series: 'all', kind: 'column' })
  expect(
    work
      .again()
      .says()
      .rows.map((row) => row[1]),
  ).toEqual(['100', '30', 'missing', '130', '-10', '125'])
})

it('H02 names the chart when a conversion removes the bridge total marks [cap:TC05]', () => {
  const work = make([100, 30, -10, 120, 15, 135])
  const before = work.files()
  work.run('setSeries', { series: 'all', kind: 'bar' })
  expect(chartReply(before, work.files(), 'Cash')).toContain(
    'Cash: The new chart no longer marks which rows are totals.',
  )
})

it('H02 carries a calculated loss and a true zero through conversion after reopening [cap:TC05]', () => {
  const work = make([10, -12, -3, null, 5, null]).again()
  work.run('setSeries', { series: 'all', kind: 'column' })
  expect(
    work
      .again()
      .says()
      .rows.map((row) => row[1]),
  ).toEqual(['10', '-12', '-3', '-5', '5', '0'])
})

it('H02 leaves a bridge without an anchor missing when converting to bars [cap:TC05]', () => {
  const work = make([null, 30, -10, null, 15, null])
  work.run('setSeries', { series: 'all', kind: 'bar' })
  expect(
    work
      .again()
      .says()
      .rows.map((row) => row[1]),
  ).toEqual(['missing', '30', '-10', 'missing', '15', 'missing'])
})

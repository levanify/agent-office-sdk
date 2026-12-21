import { readXml, writeXml } from '@office/ooxml'
import { isRefusal } from '@office/core'
import { expect, it } from 'vitest'
import { ChartShelf, shelfContext } from '../../changing/chart-shelf.ts'
import { addChart } from '../../edits/chart/add-chart.ts'
import { chartFacts } from './chart-facts.ts'

it('H14 keeps the 201st point editable beyond the agent preview', () => {
  const shelf = new ChartShelf('deck'), values = Array.from({ length: 201 }, (_, i) => i + 1)
  const data = { labels: values.map(String), series: [{ name: 'Sales', values }] }
  const ready = addChart.prepare(shelf, { on: 'page', kind: 'column', data }, shelfContext())
  if (isRefusal(ready)) throw new Error(ready.message)
  ready.run(shelf)
  expect(chartFacts(shelf, shelf.names[0] ?? '')?.points[200]).toBe('201')
})

it('H07 offers both spacing controls when Office omits default spacing [cap:TC03]', () => {
  const shelf = new ChartShelf('deck'), data = { labels: ['A'], series: [{ name: 'One', values: [1] }, { name: 'Two', values: [2] }] }
  const ready = addChart.prepare(shelf, { on: 'page', kind: 'bar', data }, shelfContext())
  if (isRefusal(ready)) throw new Error(ready.message)
  ready.run(shelf)
  const at = shelf.names[0] ?? '', files = shelf.charts.files(at)
  if (files === undefined) throw new Error('Missing chart')
  const xml = readXml(writeXml(files.xml, false).replaceAll(/<c:(gapWidth|overlap) [^>]+\/>/g, ''))
  shelf.charts.put(at, { ...files, xml })
  expect(chartFacts(shelf, at)).toMatchObject({ gap: 150, overlap: 0 })
})

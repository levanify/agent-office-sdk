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

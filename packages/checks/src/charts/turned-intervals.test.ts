import { writeXml } from '@office/ooxml'
import { expect, it } from 'vitest'
import { chartIn, inXml, type ChartAtWork } from './uploaded-chart.ts'

const data = { labels: ['East', 'West', 'Central'], series: [{ name: 'Sales', values: [35, 58, 74] }] }
function intervals(work: ChartAtWork) {
  return writeXml(work.again().files().xml, false).match(/<c:errBars>.*?<\/c:errBars>/gs) ?? []
}

it('D12 turns the error bars along with a chart that becomes horizontal bars or points [cap:TC11]', () => {
  for (const kind of ['column', 'line']) {
    const work = chartIn.deck({ kind, data })
    work.run('setSeries', { series: 'Sales', errors: { fixed: 10 } })
    work.run('setSeries', { series: 'all', kind: 'bar' })
    expect(intervals(work)).toEqual([expect.stringContaining('<c:val val="10"')])
    expect(intervals(work)[0]).not.toContain('c:errDir')
  }
  const bars = chartIn.deck({ kind: 'bar', data: { ...data, labels: [1, 2, 3] } })
  bars.run('setSeries', { series: 'Sales', errors: { fixed: 10 } })
  const copy = bars.again()
  copy.run('setSeries', { series: 'all', kind: 'scatter' })
  expect(intervals(copy)).toEqual([expect.stringContaining('<c:errDir val="y"')])
})

it('D12 repairs upright error bars of saved horizontal bars with the next change [cap:TC11]', () => {
  const work = chartIn.deck({ kind: 'bar', data })
  work.run('setSeries', { series: 'Sales', errors: { fixed: 10 } })
  const old = work.altered(inXml((text) => text.replace('<c:errBars>', '<c:errBars><c:errDir val="y"/>')))
  expect(intervals(old)[0]).toContain('c:errDir')
  old.run('setChartText', { title: 'Sales by region' })
  expect(intervals(old)).toEqual([expect.stringContaining('<c:val val="10"')])
  expect(intervals(old)[0]).not.toContain('c:errDir')
})

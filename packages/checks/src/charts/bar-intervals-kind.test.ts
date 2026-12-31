import { writeXml } from '@office/ooxml'
import { expect, it } from 'vitest'
import { chartIn, type ChartAtWork } from './uploaded-chart.ts'

const data = { labels: ['East', 'West', 'Central'], series: [{ name: 'Sales', values: [35, 58, 74] }] }
function saved(work: ChartAtWork) {
  const xml = writeXml(work.again().files().xml, false)
  return { bars: /<c:barDir val="(\w+)"/.exec(xml)?.[1], ranges: xml.match(/<c:errBars>.*?<\/c:errBars>/gs) ?? [] }
}

it('D12 turns the ranges along when columns or lines become horizontal bars [cap:TC11]', () => {
  for (const kind of ['column', 'line']) {
    const work = chartIn.deck({ kind, data })
    work.run('setSeries', { series: 'Sales', errors: { fixed: 10 } })
    expect(saved(work).ranges).toEqual([expect.stringContaining('<c:errDir val="y"')])
    work.run('setSeries', { series: 'Sales', kind: 'bar' })
    const { bars, ranges } = saved(work)
    expect(bars).toBe('bar')
    expect(ranges).toEqual([expect.stringContaining('<c:val val="10"')])
    expect(ranges[0]).not.toContain('c:errDir')
  }
})
it('D12 keeps the ranges upright when horizontal bars become columns', () => {
  const work = chartIn.deck({ kind: 'bar', data })
  work.run('setSeries', { series: 'Sales', errors: { fixed: 10 } })
  work.run('setSeries', { series: 'Sales', kind: 'column' })
  const { bars, ranges } = saved(work)
  expect(bars).toBe('col')
  expect(ranges).toEqual([expect.stringContaining('<c:val val="10"')])
  expect(ranges[0]).not.toContain('<c:errDir val="x"')
})

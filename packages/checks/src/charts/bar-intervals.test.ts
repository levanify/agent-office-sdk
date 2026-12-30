import { writeXml } from '@office/ooxml'
import { expect, it } from 'vitest'
import { chartIn, type ChartAtWork } from './uploaded-chart.ts'

const data = { labels: ['East', 'West', 'Central'], series: [{ name: 'Sales', values: [35, 58, 74] }] }
function intervals(work: ChartAtWork) {
  return writeXml(work.again().files().xml, false).match(/<c:errBars>.*?<\/c:errBars>/gs) ?? []
}

it('D12 lets horizontal bars choose the value direction for a range and its replacement [cap:TC11]', () => {
  const work = chartIn.deck({ kind: 'bar', data })
  work.run('setSeries', { series: 'Sales', errors: { fixed: 10 } })
  const first = intervals(work)
  expect(first).toHaveLength(1)
  expect(first[0]).toContain('<c:val val="10"')
  expect(first[0]).not.toContain('c:errDir')
  const copy = work.again()
  copy.run('setSeries', { series: 'Sales', errors: { percent: 5 } })
  expect(intervals(copy)).toEqual([expect.stringMatching(/percentage.*<c:val val="5"/s)])
  expect(intervals(copy)[0]).not.toContain('c:errDir')
  copy.run('setSeries', { series: 'Sales', errors: null })
  expect(intervals(copy)).toEqual([])
})

it('D12 writes custom amounts along the bar without forcing the vertical direction [cap:TC11]', () => {
  const work = chartIn.deck({ kind: 'bar', data })
  work.run('setSeries', { series: 'Sales', errors: { plus: [1, 2, 3], minus: [4, 5, 6] } })
  expect(intervals(work)).toEqual([expect.stringMatching(/<c:plus>.*<c:minus>/s)])
  expect(intervals(work)[0]).not.toContain('c:errDir')
})

it('D12 keeps vertical ranges on columns, lines and scatter points', () => {
  for (const work of [
    chartIn.deck({ kind: 'column', data }),
    chartIn.deck({ kind: 'line', data }),
    chartIn.deck({ kind: 'scatter', data: { points: [{ name: 'Sales', x: [1, 2, 3], y: [35, 58, 74] }] } }),
  ]) {
    work.run('setSeries', { series: 'Sales', errors: { fixed: 10 } })
    expect(intervals(work)).toEqual([expect.stringContaining('<c:errDir val="y"')])
  }
})

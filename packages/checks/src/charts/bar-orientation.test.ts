import { expect, it } from 'vitest'
import { chartIn, inXml, type ChartAtWork } from './uploaded-chart.ts'

function group(work: ChartAtWork) {
  const { plot } = work.again().chart().spec
  if (plot.kind !== 'axes') throw new Error('Expected bars on axes')
  return plot.groups[0]
}

it('H05 keeps spacing and signed series when rotating or reselecting columns and bars [cap:TC01]', () => {
  const series = [{ name: 'Net', values: [10, -4] }, { name: 'Gross', values: [20, -8] }]
  for (const stacked of [false, true]) {
    for (const count of [1, 2]) {
      const kind = stacked ? 'stacked_column' : 'column', data = { labels: ['A', 'B'], series: series.slice(0, count) }
      const work = chartIn.deck({ kind, data }), spacing = { gap: 23, overlap: stacked ? 100 : -40 }
      work.run('setChartStyle', spacing)
      const rows = work.says().rows, ids = group(work).series.map((s) => s.number)
      for (const direction of ['column', 'bar', 'column']) {
        const change = { series: 'all', kind: stacked ? `stacked_${direction}` : direction }
        expect(work.run('setSeries', change).undo()).toBeUndefined()
        work.run('setSeries', change)
        const after = group(work)
        expect.soft(after).toMatchObject({ ...spacing, kind: direction })
        expect(after.series.map((s) => s.number)).toEqual(ids)
        expect(work.again().says().rows).toEqual(rows)
      }
    }
  }
})

it('H09 preserves native omissions on rotation and changes overlap only when stacking changes [cap:TC01]', () => {
  const work = chartIn.deck().altered(inXml((xml) => xml.replaceAll(/<c:(gapWidth|overlap) [^>]+\/>/g, '')))
  work.run('setSeries', { series: 'all', kind: 'bar' })
  expect.soft(group(work)).toMatchObject({ kind: 'bar', gap: undefined, overlap: undefined })
  work.run('setChartStyle', { gap: 15, overlap: 25 })
  work.run('setSeries', { series: 'all', kind: 'stacked_column' })
  expect(group(work)).toMatchObject({ kind: 'column', stack: 'stacked', gap: 15, overlap: 100 })
})

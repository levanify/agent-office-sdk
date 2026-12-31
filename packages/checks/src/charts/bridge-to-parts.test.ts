import { chartReply } from '@office/draw'
import { expect, it } from 'vitest'
import { chartIn } from './uploaded-chart.ts'

const turned = (kind: string) => {
  const chart = chartIn.deck({
    kind: 'bridge',
    totals: [1, 3, 5],
    data: {
      labels: ['Start', 'Price', 'Subtotal', 'Volume', 'Close'],
      series: [{ name: 'Step', values: [100, 20, null, 15, null] }],
    },
  })
  const before = chart.files()
  chart.run('setSeries', { series: 'all', kind })
  return {
    rows: chart.says().rows.map((row) => row.at(-1)),
    reply: chartReply(before, chart.files(), 'Bridge').join(' '),
  }
}
const steps = ['100', '20', 'missing', '15', 'missing']
it('H02 does not count the totals of a bridge again as slices of a pie [cap:TC05]', () => {
  expect(turned('pie').rows).toEqual(steps)
})
it('H02 does not count the totals of a bridge again as parts of a doughnut [cap:TC05]', () => {
  expect(turned('doughnut').rows).toEqual(steps)
})
it('H02 does not count the totals of a bridge again as tiles of a treemap [cap:TC05]', () => {
  expect(turned('treemap').rows).toEqual(steps)
})
it('H02 does not count the totals of a bridge again as rings of a sunburst [cap:TC05]', () => {
  expect(turned('sunburst').rows).toEqual(steps)
})
it('H02 names the rows of the totals that a pie leaves out [cap:TC05]', () => {
  expect(turned('pie').reply).toContain('3, 5')
})
it('H02 still shows the totals of a bridge as bars beside its steps [cap:TC05]', () => {
  expect(turned('bar').rows).toEqual(['100', '20', '120', '15', '135'])
})

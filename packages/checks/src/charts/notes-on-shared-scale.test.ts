import { expect, it } from 'vitest'
import { chartIn, inXml } from './uploaded-chart.ts'

function notes(deleted: 1 | 2, starts: { readonly revenue: number; readonly margin: number }): string {
  const work = chartIn.deck({
    data: { labels: ['A', 'B', 'C', 'D'], series: [{ name: 'Revenue', values: [150, 190, 260, 300] }] },
  })
  work.run('addSeries', {
    kind: 'line',
    axis: 'second',
    data: { series: [{ name: 'Margin', values: [0.12, 0.35, 0.19, 0.42], format: '0%' }] },
  })
  work.run('setAxis', { axis: 'values', shown: true, least: starts.revenue, most: 400 })
  work.run('setAxis', { axis: 'second_values', shown: true, least: starts.margin, most: 0.5 })
  let n = 0
  const file = work.altered(
    inXml((xml) =>
      xml.replace(/<c:valAx>.*?<\/c:valAx>/gs, (axis) =>
        ++n === deleted ? axis.replace('<c:delete val="0"', '<c:delete val="1"') : axis,
      ),
    ),
  )
  return file.says().notes.join(' ')
}
const sizes = 'The sizes of the marks do not compare the numbers'
it('H14 says nothing about the start of a value axis that is deleted while another is left [cap:TC11]', () => {
  expect(notes(1, { revenue: 100, margin: 0 })).not.toContain('not at 0')
  expect(notes(2, { revenue: 0, margin: 0.1 })).not.toContain('not at 0')
})
it('H14 warns that columns drawn on the axis of the line do not start at 0 [cap:TC11]', () => {
  const told = notes(1, { revenue: 0, margin: 0.1 })
  expect(told).toContain('The second value axis starts at 10%, not at 0')
  expect(told).toContain(sizes)
})
it('H14 keeps the warning about the axis that is left when the other is deleted [cap:TC11]', () => {
  const told = notes(2, { revenue: 100, margin: 0 })
  expect(told).toContain('The value axis starts at 100, not at 0')
  expect(told).toContain(sizes)
})
it('H14 tells an agent that columns do not fit on the axis of the line when their own is deleted [cap:TC11]', () => {
  expect(notes(1, { revenue: 0, margin: 0 })).toContain(
    'Some numbers lie outside the second value axis, which was set to start at 0% and end at 50%',
  )
})

import { writeXml } from '@office/ooxml'
import { expect, it } from 'vitest'
import { chartIn, type ChartAtWork } from './uploaded-chart.ts'

const values = (margin = [0.1, 0.3]) => ({
  labels: ['East', 'West'],
  series: [{ name: 'Revenue', values: [1000, 2000], format: '#,##0' }, { name: 'Margin', values: margin, format: '0%' }],
})
const move = { series: 'Margin', kind: 'line', axis: 'second' }
const average = { straight: { averageOf: 'Margin', name: 'Mean' } }
function onAxis(work: ChartAtWork, axis: 'first' | 'second') {
  const { plot } = work.again().chart().spec
  if (plot.kind !== 'axes') throw new Error('Expected a mixed chart')
  return plot.groups.filter((g) => g.on === axis).flatMap((g) => g.series.map((s) => s.name?.text ?? '')).sort((a, b) => a.localeCompare(b))
}

it('H06 moves margin and its dependent comparisons together without moving revenue targets [cap:TC11]', () => {
  const work = chartIn.deck({ data: values() })
  work.run('addSeries', average)
  work.run('addSeries', { straight: { averageOf: 'Mean', name: 'Again' } })
  work.run('addSeries', { straight: { at: 1500, name: 'Plan' } })
  const before = work.says(), change = work.run('setSeries', move)
  expect.soft(onAxis(work, 'second')).toEqual(['Again', 'Margin', 'Mean'])
  expect.soft(onAxis(work, 'first')).toEqual(['Plan', 'Revenue'])
  expect(change.undo()).toBeUndefined()
  expect(work.again().says()).toEqual(before)
  work.run('setSeries', move)
  work.run('setSeries', move)
  work.run('setSeries', { series: 'Margin', axis: 'first' })
  expect(writeXml(work.again().files().xml, false).match(/<c:valAx>/g)).toHaveLength(1)
})

it('H09 saves the same secondary scale and fresh average when margin moves before or after adding a line [cap:TC11]', () => {
  for (const moveFirst of [true, false]) {
    const work = chartIn.deck({ data: values() })
    if (moveFirst) work.run('setSeries', move)
    work.run('addSeries', average)
    if (!moveFirst) work.run('setSeries', move)
    const copy = work.again(), xml = writeXml(copy.files().xml, false)
    expect(xml).toMatch(/<c:barChart>.*?Revenue.*?<\/c:barChart>/s)
    expect(xml.match(/<c:lineChart>.*?<\/c:lineChart>/gs)).toHaveLength(1)
    expect(copy.says().notes).toContain('On the second axis: Margin, Mean')
    expect(copy.says().rows[0]).toEqual(['East', '1,000', '10%', '20%'])
    copy.run('setChartData', { data: values([0.2, 0.4]) })
    expect(copy.again().says().rows[1]).toEqual(['West', '2,000', '40%', '30%'])
    expect(onAxis(copy, 'second')).toEqual(['Margin', 'Mean'])
  }
})

it('H04 honors the explicit axis of fixed and average lines and preserves independent positions [cap:TC11]', () => {
  const work = chartIn.deck({ data: values() })
  work.run('setSeries', move)
  work.run('addSeries', { straight: { at: 0.15, name: 'Floor' }, axis: 'second' })
  work.run('addSeries', { ...average, axis: 'first' })
  expect(onAxis(work, 'second')).toEqual(['Floor', 'Margin'])
  expect(onAxis(work, 'first')).toEqual(['Mean', 'Revenue'])
  work.run('setSeries', { series: 'Margin', axis: 'first' })
  expect(onAxis(work, 'second')).toEqual(['Floor'])
})

it('H06 refuses to move the last primary source and its average off the primary axis [cap:TC11]', () => {
  const work = chartIn.deck({ data: { series: [{ name: 'Margin', values: [0.1, 0.3] }] } })
  work.run('addSeries', average)
  const before = work.says()
  expect(work.ask('setSeries', move)).toMatchObject({ refused: 'no_first_axis' })
  expect(work.again().says()).toEqual(before)
})

it('H04 keeps a sheet average on the secondary scale after a cell edit and reopen [cap:TC11]', () => {
  const work = chartIn.sheet()
  work.run('addSeries', { straight: { averageOf: 'B', name: 'Mean' } })
  work.run('setSeries', { ...move, series: 'B' })
  work.run('setCells', { at: 'Sheet1!C2', values: [[8]] })
  expect(onAxis(work, 'second')).toEqual(['B', 'Mean'])
  expect(work.again().says().rows[0]).toEqual(['a', '10', '8', '5'])
})

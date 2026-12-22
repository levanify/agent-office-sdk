import { readDeck, shapesOn } from '@office/deck'
import { child } from '@office/ooxml'
import { expect, it } from 'vitest'
import { linesOf } from './points-of-series.ts'
import { chartIn, type ChartAtWork } from './uploaded-chart.ts'

const data = {
  labels: ['North', 'South'],
  series: [
    { name: 'Sales', values: [91, 88] },
    { name: 'Costs', values: [34, 40] },
    { name: 'Actual', values: [7, 8] },
    { name: 'Plan', values: [9, 10] },
  ],
}
function combination() {
  const work = chartIn.deck({ kind: 'combo', position: { x: 72, y: 96, width: 470, height: 295 }, data })
  work.run('setSeries', { series: 'Actual', kind: 'line', axis: 'second' })
  return work
}
function anchor(work: ChartAtWork) {
  const pack = work.pack()
  const { deck } = readDeck(work.file())
  const slide = deck.slides[0]?.path ?? ''
  const frame = shapesOn(deck.tree(slide)).find((shape) => shape.kind === 'chart')
  expect(frame?.name).toBe('Chart 1')
  expect(child(frame?.shown, 'p:xfrm')).toBeDefined()
  const chart = pack.relations(slide).filter((r) => r.type.endsWith('/chart'))
  expect(chart).toHaveLength(1)
  return { frame: frame?.shown, chart }
}
function contents(work: ChartAtWork) {
  const reopened = work.again()
  return {
    anchor: anchor(reopened),
    series: linesOf(reopened.chart()).map((s) => [s.number, s.name?.text, s.values.values]),
  }
}
it('H04 moves a second-axis line and edits its data without moving the frame through undo and PPTX reopen [cap:SL-32] [cap:CMD-DECK-MOVE-SERIES]', () => {
  const work = combination()
  const before = contents(work)
  expect(before.series).toEqual([
    [0, 'Sales', [91, 88]],
    [1, 'Costs', [34, 40]],
    [3, 'Plan', [9, 10]],
    [2, 'Actual', [7, 8]],
  ])
  const peer = work.twin(),
    other = work.twin()
  const move = work.ask('moveSeries', { series: 'Actual', to: 'earlier' })
  expect(move).toHaveProperty('recorded')
  if ('refused' in move) throw new Error(move.message)
  const moved = contents(work)
  expect(moved).toEqual({
    anchor: before.anchor,
    series: [
      [0, 'Sales', [91, 88]],
      [1, 'Costs', [34, 40]],
      [2, 'Actual', [7, 8]],
      [3, 'Plan', [9, 10]],
    ],
  })
  expect(peer.also(move.recorded)).toBeUndefined()
  expect(contents(peer)).toEqual(moved)
  other.run('moveSeries', { series: 'Plan', to: 2 })
  expect(other.also(move.recorded)).toBe('clash')
  const values = work.run('setChartData', {
    data: { ...data, series: data.series.map((s) => (s.name === 'Actual' ? { ...s, values: [17, 28] } : s)) },
  })
  expect(contents(work)).toEqual({
    anchor: before.anchor,
    series: [
      [0, 'Sales', [91, 88]],
      [1, 'Costs', [34, 40]],
      [2, 'Actual', [17, 28]],
      [3, 'Plan', [9, 10]],
    ],
  })
  expect(values.undo()).toBeUndefined()
  expect(contents(work)).toEqual(moved)
  expect(move.undo()).toBeUndefined()
  expect(contents(work)).toEqual(before)
})
it('H04 refuses to cross plot groups and moves by one place within the second group [cap:SL-32]', () => {
  const work = combination(),
    before = contents(work)
  expect(work.ask('moveSeries', { series: 3, to: 'earlier' })).toHaveProperty('refused', 'invalid')
  expect(work.ask('moveSeries', { series: 2, to: 'later' })).toHaveProperty('refused', 'invalid')
  expect(contents(work)).toEqual(before)
  expect(work.ask('moveSeries', { series: 3, to: 'later' })).toHaveProperty('recorded')
  expect(work.again().says().columns).toEqual(['Label', 'Sales', 'Costs', 'Actual', 'Plan'])
})

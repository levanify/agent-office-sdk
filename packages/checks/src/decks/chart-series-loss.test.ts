import { changed } from '@office/deck'
import { expect, it } from 'vitest'
import { TryDeck } from './try-deck.ts'

const chart = 'Slide 1/Sales'
const north = { name: 'North', values: [10, 20, 30, 40] },
  south = { name: 'South', values: [1, 2, 3, 4] },
  east = { name: 'East', values: [8, 9, 10, 11] }
const data = (...series: readonly (typeof north)[]) => ({
  labels: series[0]?.values.map((_, i) => 'Q' + String(i + 1)),
  series,
})
const dots = (...series: readonly (typeof north)[]) => ({
  points: series.map(({ name, values }) => ({ name, x: values, y: values.map((n) => n * 2) })),
})
function replace(before: object, after: object, kind = 'column') {
  const f = new TryDeck()
  f.does(
    { edit: 'addSlide', where: 'end', layout: 'Blank' },
    {
      edit: 'addChart',
      kind,
      on: 'Slide 1',
      name: 'Sales',
      data: before,
      ...(kind === 'bridge' ? { totals: [1] } : {}),
    },
  )
  const edit = f.does({ edit: 'setChartData', chart, data: after })
  const notes = changed(f.deck, edit, { read: new Set(), most: 50 }).notes.join(' ')
  const undo = f.shared.accept(edit.undo, { now: f.context().now, fresh: 'no' }, undefined, 'undo')
  if ('refusal' in undo) throw Error(undo.refusal.message)
  const reversed = changed(f.deck, undo, { read: new Set(), most: 50 }).notes.join(' ')
  expect(reversed).not.toContain('South was replaced by East')
  return notes
}

it('D12 names a lost series even when the remaining series grows [cap:CMD-DECK-SET-CHART-DATA]', () => {
  for (const make of [data, dots]) {
    const more = { ...south, values: [1, 2, 3, 4, 5, 6, 7, 8, 9] }
    const notes = replace(make(north, south), make(more), make === dots ? 'scatter' : 'column')
    expect(notes).toContain('North')
    expect(notes).not.toContain('numbers are gone')
  }
})
it('D12 reports a new series in place of the previous one [cap:CMD-DECK-SET-CHART-DATA]', () => {
  expect(replace(data(north, south), data(north, east))).toContain('South was replaced by East')
})
it('D12 names a replacement of both coordinates of the scatter series [cap:CMD-DECK-SET-CHART-DATA]', () => {
  expect(replace(dots(south), dots(east), 'scatter')).toContain('South was replaced by East')
})
it('D12 leaves a move or a rename with one correction quiet [cap:CMD-DECK-SET-CHART-DATA]', () => {
  for (const make of [data, dots]) {
    const kind = make === dots ? 'scatter' : 'column'
    expect(replace(make(north, south), make(south, north), kind)).toBe('')
    expect(replace(make(south), make({ ...east, values: [0, 2, 3, 4] }), kind)).toBe('')
  }
})
it('D12 counts only lost source steps in a bridge [cap:CMD-DECK-SET-CHART-DATA]', () => {
  expect(replace(data(north), data({ ...north, values: [10, 20, 30] }), 'bridge')).toContain('1 number is gone')
})

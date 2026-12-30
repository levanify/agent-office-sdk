import { changed } from '@office/deck'
import { expect, it } from 'vitest'
import { TryDeck } from './try-deck.ts'

const north = { name: 'North', values: [1, 2] },
  south = { name: 'South', values: [3, 4] },
  east = { name: 'East', values: [5, 6] }
const table = (...series: readonly (typeof north)[]) => ({ labels: ['Q1', 'Q2'], series })
const scatter = (...series: readonly (typeof north)[]) => ({
  points: series.map(({ name, values }) => ({ name, x: [1, 2], y: values })),
})

function batch(original: object, reduced: object, restored: object, kind = 'column') {
  const f = new TryDeck(undefined, { linked: { number: 8, shown: '8', mark: 'eight' } })
  const replace = { edit: 'setChartData', chart: 'Slide 1/Sales' }
  f.does(
    { edit: 'addSlide', where: 'end', layout: 'Blank' },
    { edit: 'addChart', kind, on: 'Slide 1', name: 'Sales', data: original },
  )
  const edit = f.does({ ...replace, data: reduced }, { ...replace, data: restored })
  return changed(f.deck, edit, { read: new Set(), most: 50 }).notes
}

it('D12 ignores a restored series but names the one still missing after the same call [cap:CMD-DECK-SET-CHART-DATA]', () => {
  const all = table(north, south, east)
  expect(batch(all, table(south), table(east, south, north))).toEqual([])
  const missing = batch(all, table(south), table(south, north)).join(' ')
  expect(missing).toContain('East')
  expect(missing).toContain('2 numbers')
  expect(missing).not.toContain('North')
})
it('D12 recognises restored coordinates in a scatter chart [cap:CMD-DECK-SET-CHART-DATA]', () => {
  const all = scatter(north, south)
  expect(batch(all, scatter(south), all, 'scatter')).toEqual([])
})
it('D12 distinguishes a restored workbook link from the same number typed in its place [cap:CMD-DECK-SET-CHART-DATA]', () => {
  const other = { name: 'South', values: [1] }
  const original = { labels: ['Q1'], artifact: 'a_model', series: [{ name: 'North', values: 'Model!B2' }, other] }
  const reduced = { labels: ['Q1'], series: [other] }
  expect(batch(original, reduced, original)).toEqual([])
  const now = { ...reduced, series: [{ name: 'North', values: [8] }, other] }
  const warning = batch(original, reduced, now).join(' ')
  expect(warning).toContain('Model!B2')
  expect(warning).not.toContain('Removed series')
})

import { isRefusal } from '@office/core'
import { readDeck } from '@office/deck'
import { chartFacts } from '@office/draw/editor'
import { expect, it } from 'vitest'
import { chartIn, type ChartAtWork } from './uploaded-chart.ts'

function shortcut(work: ChartAtWork): boolean {
  const { deck } = readDeck(work.file())
  const at = deck.charts.find(work.name)
  if (isRefusal(at)) throw new Error(at.message)
  const facts = chartFacts(deck, at)
  if (facts === undefined || !facts.editable) throw new Error('Chart cannot be edited')
  return facts.canSwitchPoints
}
it('H05 D12 requires numeric categories and compatible X values before offering a conversion [cap:SL-32] [cap:TC13]', () => {
  const text = chartIn.deck()
  expect(shortcut(text)).toBe(false)
  expect(text.ask('setSeries', { series: 'all', kind: 'scatter' })).toMatchObject({ refused: 'needs_data' })
  const a = { name: 'A', x: [2, 6], y: [9, 13] },
    b = { name: 'B', x: [2, 7], y: [17, 21] }
  const different = chartIn.deck({ kind: 'scatter', data: { points: [a, b] } })
  expect(shortcut(different)).toBe(false)
  expect(different.ask('setSeries', { series: 'all', kind: 'column' })).toMatchObject({ refused: 'needs_data' })
  expect(shortcut(chartIn.deck({ kind: 'bubble', data: { points: [{ ...a, size: [6, 11] }] } }))).toBe(false)
  expect(shortcut(chartIn.deck({ kind: 'scatter', data: { points: [a, { ...b, x: [2, 6] }] } }))).toBe(true)
})

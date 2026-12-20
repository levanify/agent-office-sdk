import { readDeck } from '@office/deck'
import { writeXml } from '@office/ooxml'
import { expect, it } from 'vitest'
import { chartIn } from './uploaded-chart.ts'

const position = { x: 40, y: 80, width: 800, height: 280 }
const hosts = [chartIn.deck, chartIn.sheet, chartIn.text]

it('H09 reopens a reversed stack in all three Office hosts [cap:TC08] [cap:CMD-DECK-MOVE-SERIES] [cap:CMD-SPREADSHEET-MOVE-SERIES] [cap:CMD-DOCUMENT-MOVE-SERIES]', () => {
  for (const make of hosts) {
    const work = make({ kind: 'stacked_area' }), before = work.says().columns
    expect(work.ask('moveSeries', { series: 'all', to: 'reverse' })).toHaveProperty('recorded')
    expect(work.again().says().columns).toEqual([before[0], ...before.slice(1).reverse()])
  }
})

it('H09 preserves the raw target behind percentage labels in all three Office hosts [cap:TC02] [cap:CMD-DECK-SET-AXIS] [cap:CMD-SPREADSHEET-SET-AXIS] [cap:CMD-DOCUMENT-SET-AXIS]', () => {
  for (const make of hosts) {
    const work = make({ kind: 'stacked_bar' }), before = work.says().rows
    expect(work.ask('setAxis', { axis: 'values', unit: 100, unitShown: false, shown: true, format: '0%' })).toHaveProperty('recorded')
    const reopened = work.again()
    expect(reopened.says().notes).toContain('100% on the value axis represents 100')
    expect(reopened.says().rows).toEqual(before)
  }
})

it('H09 reopens a dashed bridge stroke without changing any steps in all three Office hosts [cap:CMD-DECK-SET-FINANCE-PARTS] [cap:CMD-SPREADSHEET-SET-FINANCE-PARTS] [cap:CMD-DOCUMENT-SET-FINANCE-PARTS]', () => {
  for (const make of hosts) {
    const data = make === chartIn.sheet ? { range: 'Sheet1!A1:B4' } : { labels: ['Start', 'Loss', 'End'], series: [{ name: 'Amount', values: [30, -5, null] }] }
    const work = make({ kind: 'bridge', data }), before = work.says().rows
    expect(work.ask('setFinanceParts', { connectors: { colour: '#4080AA', width: 2, dash: 'dashed' } })).toHaveProperty('recorded')
    const reopened = work.again(), xml = writeXml(reopened.files().xml, false)
    expect(xml).toContain('<a:prstDash val="dash"')
    expect(xml).toContain('4080AA')
    expect(reopened.says().rows).toEqual(before)
  }
})

it('D04 refuses a partially weighted Marimekko and accepts a balanced retry [cap:TC07] [cap:CMD-DECK-ADD-MEKKO]', () => {
  const work = chartIn.deck(), first = { label: 'A', values: [1, 2], width: 2 }, second = { label: 'B', values: [3, 1] }
  const input = { slide: 'Slide 1', name: 'Split', position, mode: 'percent', series: ['X', 'Y'] }
  expect(work.ask('addMekko', { ...input, columns: [first, second] })).toHaveProperty('refused', 'invalid')
  expect(work.ask('addMekko', { ...input, columns: [first, { ...second, width: 2 }] })).toHaveProperty('recorded')
})

it('D04 persists a leap day milestone in a native timeline [cap:CMD-DECK-ADD-SHAPE]', () => {
  const work = chartIn.deck()
  const timeline = { start: '2028-02-28', end: '2028-03-02', scale: 'day', locale: 'fr', anchors: [], rows: [
    { id: 'r1', label: 'Build', items: [{ id: 'a', kind: 'milestone', label: 'Ship', date: '2028-02-29' }] },
  ] }
  expect(work.ask('addShape', { slide: 'Slide 1', name: 'Plan', position, kind: 'timeline', timeline })).toHaveProperty('recorded')
  const { deck } = readDeck(work.again().file(), 'Timeline')
  expect(work.again().pack().text(deck.slides[0]?.path ?? '')).toContain('Ship')
})

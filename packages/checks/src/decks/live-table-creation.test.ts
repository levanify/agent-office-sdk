import { expect, it } from 'vitest'
import { shapesOn, valueAt } from '@office/deck'
import { at } from '@office/ooxml'
import { filled, TryDeck, reopened } from './try-deck.ts'

const source = { artifact: 'a_1', range: "'Cost plan'!$Z$7:$AA$8", sourceRevision: 2 }
const add = {
  edit: 'addTable',
  slide: 'Slide 2',
  name: 'Forecast',
  position: { x: 20, y: 40, width: 200, height: 100 },
  source,
}
const start = () =>
  new TryDeck(filled().save(), { names: 'm', linked: { number: 45, shown: '45.0', mark: 'q/r_1|one' } })
it('L01 creates a live model frame with explicit bounds from a quoted range across column Z [cap:SL-34] [cap:CMD-DECK-ADD-TABLE]', () => {
  const file = start()
  expect(file.tries({ ...add, rows: 2, columns: 2, columnWidths: [1, 2] })).toHaveProperty('edits')
  const deck = reopened(file.deck)
  const shape = shapesOn(deck.tree(deck.slides[1]?.path ?? '')).find((s) => s.name === 'Forecast')
  if (shape === undefined) throw new Error('No frame')
  expect(at(shape.shown, 'p:xfrm', 'a:off')?.attributes).toMatchObject({ x: '254000', y: '508000' })
  expect(at(shape.shown, 'p:xfrm', 'a:ext')?.attributes).toMatchObject({ cx: '2540000', cy: '1270000' })
  expect(valueAt(deck, 'Slide 2/Forecast')?.shown).toEqual([
    ['45.0', '45.0'],
    ['45.0', '45.0'],
  ])
  expect(deck.margin.links.map((l) => [deck.addressOf(l.at), l.address])).toContainEqual([
    'Slide 2/Forecast/B2/link 1',
    "'Cost plan'!AA8",
  ])
})
it('L01 rejects stale, ambiguous, partial or oversized live slide tables before allocating a frame [cap:SL-34]', () => {
  const file = start(),
    before = file.save()
  expect(file.tries({ ...add, source: { ...source, sourceRevision: 1 } })).toHaveProperty(
    'message',
    expect.stringContaining('revision changed'),
  )
  for (const extra of [
    { content: [['override']] },
    { rows: 1 },
    { columns: 4 },
    { columnWidths: [1] },
    ...[
      'A1:B2',
      'Sheet1!A0',
      'Sheet1!B2:A1',
      'Sheet1!A1:XFD1048576',
      'Sheet1!A1:BX1',
      'Sheet1!A1:B251',
      'Sheet1!XFE1',
      'Sheet1!A1048577',
    ].map((range) => ({ source: { ...source, range } })),
  ]) {
    expect(file.tries({ ...add, ...extra })).toHaveProperty('refused', 'invalid')
  }
  expect(file.save()).toEqual(before)
})

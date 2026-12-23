import { read, readDeck, shapesOn, type DeckReader } from '@office/deck'
import { checkPackage, OfficePackage } from '@office/ooxml'
import { isRefusal, type Role } from '@office/core'
import { expect, it } from 'vitest'
import { asFile, filled, reopened } from './try-deck.ts'

const ask = (deck: DeckReader, what: 'content' | 'object', place: string, role: Role = 'editor') => {
  const part = read(deck, { what, place, role, after: undefined, limit: 100 })
  if (isRefusal(part)) throw new Error(part.message)
  return (what === 'object' ? part.objects : part.text) ?? []
}
const heard = (deck: DeckReader, slide = 'Slide 3', role?: Role): readonly string[] =>
  ask(deck, 'content', slide, role)
    .filter((entry) => entry.kind !== 'speaker notes')
    .map((entry) => entry.place.split('/').at(-1) ?? '')
const painted = (deck: DeckReader, slide = 2): readonly string[] =>
  shapesOn(deck.tree(deck.slides[slide]?.path ?? '')).map((s) => s.name)
const listed = ['Slide 3/Chart 6', 'Slide 3/Title 1']

it('D08 reads objects in their own order, whatever is painted in front, also after saving [cap:SL-66]', () => {
  const file = filled(),
    [before, looks] = [heard(file.deck), painted(file.deck)]
  file.does({ edit: 'arrangeShapes', shapes: listed, read: 'listed' })
  const after = ['Chart 6', 'Title 1', ...before.filter((name) => name !== 'Chart 6' && name !== 'Title 1')]
  expect(before.slice(0, 2)).not.toEqual(['Chart 6', 'Title 1'])
  expect(heard(file.deck)).toEqual(after)
  expect(heard(file.deck, 'Slide 3', 'viewer')).toEqual(after)
  expect(painted(file.deck)).toEqual(looks)
  const again = reopened(file.deck)
  expect(heard(again)).toEqual(after)
  expect(painted(again)).toEqual(looks)
  expect(checkPackage(OfficePackage.open(asFile(file.deck)))).toEqual([])
})
it('D08 keeps the reading order in copies and after deleting, and gives it up again [cap:SL-66]', () => {
  const file = filled(),
    plain = asFile(file.deck),
    before = heard(file.deck)
  const change = file.does({ edit: 'arrangeShapes', shapes: listed, read: 'listed' })
  file.shared.takeBack(change)
  expect(Buffer.compare(asFile(file.deck), plain)).toBe(0)
  file.does(
    { edit: 'arrangeShapes', shapes: listed, read: 'listed' },
    { edit: 'duplicateSlide', slide: 'Slide 3' },
    { edit: 'deleteShapes', shapes: ['Slide 4/Chart 6'] },
  )
  const { deck } = readDeck(asFile(file.deck))
  expect(heard(deck).slice(0, 2)).toEqual(['Chart 6', 'Title 1'])
  expect(heard(deck, 'Slide 4')[0]).toBe('Title 1')
  file.does({ edit: 'arrangeShapes', shapes: listed, read: 'painted' })
  expect(heard(file.deck)).toEqual(before)
  expect(file.tries({ edit: 'arrangeShapes', shapes: ['Slide 1/Title 1', ...listed], read: 'listed' })).toMatchObject({
    refused: 'invalid',
  })
})
it('D08 reads the description of a table, a chart and a group beside its content [cap:SL-66]', () => {
  const file = filled(),
    said = { 'Slide 2/Table 2': 'Costs by year', 'Slide 3/Chart 6': 'Sales rise', 'Slide 3/Group 5': 'Two circles' }
  for (const [shape, description] of Object.entries(said))
    file.does({ edit: 'setShapeStyle', shapes: [shape], look: { description } })
  const again = reopened(file.deck)
  for (const [shape, description] of Object.entries(said))
    expect(ask(again, 'object', shape)[0]).toMatchObject({ description })
  expect(ask(again, 'object', 'Slide 2/Table 2')[0]?.text).not.toBe('Costs by year')
})

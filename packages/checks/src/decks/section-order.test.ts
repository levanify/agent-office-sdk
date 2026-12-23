import { isRefusal } from '@office/core'
import { readDeck, saveSnapshot, type DeckReader } from '@office/deck'
import { checkPackage, OfficePackage } from '@office/ooxml'
import { expect, it } from 'vitest'
import { asFile, TryDeck } from './try-deck.ts'

it('D06 D02 moves a folded group with its skipped member and preserves native headings on reopen [cap:SL-08] [cap:CMD-DECK-SET-SECTION]', () => {
  const file = new TryDeck()
  file.does(
    ...['Intro', 'Aside', 'Result', 'End'].map((title) => ({
      edit: 'addSlide',
      layout: 'Title Only',
      title,
      where: 'end',
    })),
    { edit: 'setSlide', slide: 'Slide 2', hidden: true },
  )
  const original = file.deck.slides.map((slide) => slide.id)
  const slides = original.slice(1, 3)
  const created = file.tries({ edit: 'setSection', slides, name: 'Review', collapsed: true })
  expect(created).not.toHaveProperty('refused')
  if (isRefusal(created)) throw Error(created.message)
  const rows = (deck: DeckReader) =>
    deck.sections.map((entry) => [
      entry.name,
      'collapsed' in entry && entry.collapsed === true,
      deck.slides.filter((slide) => slide.section === entry.id).map((slide) => slide.id),
    ])
  const prefix = ['Default Section', false, original.slice(0, 1)],
    group = ['Review', true, slides],
    suffix = ['Default Section', false, original.slice(3)]
  expect(rows(file.deck)).toEqual([prefix, group, suffix])
  const move = file.does({ edit: 'setSection', slides, where: 'start' })
  const ids = file.deck.sections.map((s) => s.id)
  expect(new Set(ids).size).toBe(3)
  expect(rows(file.deck)).toEqual([group, prefix, suffix])
  const bytes = asFile(file.deck)
  expect(checkPackage(OfficePackage.open(bytes))).toEqual([])
  const imported = readDeck(bytes).deck
  expect(imported.sections.map((s) => s.id)).toEqual(ids)
  expect(rows(imported)).toEqual([group, prefix, suffix])
  expect(imported.slides.map((s) => imported.tree(s.path)?.attributes['show'])).toEqual([
    '0',
    undefined,
    undefined,
    undefined,
  ])
  const resumed = new TryDeck(saveSnapshot(imported))
  expect(rows(resumed.deck)).toEqual([group, prefix, suffix])
  resumed.does({ edit: 'setSection', slides, collapsed: false, where: { after: 'Slide 4' } })
  expect(rows(resumed.deck)).toEqual([prefix, suffix, ['Review', false, slides]])
  file.shared.takeBack(move)
  expect(rows(file.deck)).toEqual([prefix, group, suffix])
  expect(file.deck.slides.map((s) => s.id)).toEqual(original)
  file.shared.takeBack(created)
  expect(file.deck.sections).toEqual([])
  file.shared.replay(created)
  file.shared.replay(move)
  expect(rows(file.deck)).toEqual([group, prefix, suffix])
})

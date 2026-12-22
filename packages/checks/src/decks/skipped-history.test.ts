import { read, readDeck, saveSnapshot } from '@office/deck'
import { expect, it } from 'vitest'
import { asFile, changedFile, TryDeck } from './try-deck.ts'

it('D06 E08 restores an imported exclusion by stable slide ID when undoing a reveal after reordering [cap:SL-04] [cap:SL-07] [cap:CMD-DECK-SET-SLIDE]', () => {
  const source = new TryDeck()
  source.does(
    { edit: 'addSlide', layout: 'Title Only', title: 'Details', where: 'end' },
    { edit: 'addSlide', layout: 'Blank', where: 'end' },
    { edit: 'setSlide', slide: 'Slide 1', hidden: true },
  )
  const bytes = changedFile(asFile(source.deck), (path, text) =>
    path.startsWith('ppt/slides/') ? text.replace(' show="0"', ' show="off"') : text,
  )
  const file = new TryDeck(saveSnapshot(readDeck(bytes).deck))
  const entry = file.deck.slides[0]
  if (!entry) throw Error('Missing slide')
  const status = () => {
    const outline = read(file.deck, { what: 'outline', place: entry.id, role: 'editor', limit: 1, after: undefined })
    if ('refused' in outline) throw Error(outline.message)
    const current = outline.outline?.[0]
    return [current?.place, current?.title.includes('hidden')]
  }
  const reveal = file.does({ edit: 'setSlide', slide: entry.id, hidden: false })
  expect(status()).toEqual(['Slide 1', false])
  file.does({ edit: 'moveSlides', slides: [entry.id], where: 'end' })
  file.shared.takeBack(reveal)
  expect(file.deck.tree(entry.path)?.attributes['show']).toBe('off')
  expect(status()).toEqual(['Slide 2', true])
  file.shared.replay(reveal)
  expect(status()).toEqual(['Slide 2', false])
})

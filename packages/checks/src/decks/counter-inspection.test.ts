import { isRefusal } from '@office/core'
import { read, readDeck, saveSnapshot, type DeckReader } from '@office/deck'
import { child, everyElement, readXml, textOf } from '@office/ooxml'
import { expect, it } from 'vitest'
import { slideText } from './known-decks.ts'
import { asFile, changedFile, TryDeck } from './try-deck.ts'

function shifted() {
  const source = new TryDeck()
  source.does(
    ...['Opening', 'Aside', 'Summary'].map((title) => ({
      edit: 'addSlide',
      layout: 'Title Only',
      where: 'end',
      title,
    })),
    { edit: 'setFooter', number: true },
  )
  const imported = changedFile(asFile(source.deck), (path, text) =>
    path === 'ppt/presentation.xml' ? text.replace('<p:presentation ', '<p:presentation firstSlideNum="25" ') : text,
  )
  const file = new TryDeck(saveSnapshot(readDeck(imported).deck))
  expect(file.deck.tree(file.deck.main)?.attributes['firstSlideNum']).toBe('25')
  file.does({ edit: 'moveSlides', slides: ['Slide 3', 'Slide 2'], where: 'start' })
  return file
}
function numbers(deck: DeckReader) {
  const bytes = asFile(deck)
  return deck.slides.map((_, i) =>
    [...everyElement(readXml(slideText(bytes, i + 1)))]
      .filter((e) => e.name === 'a:fld' && e.attributes['type'] === 'slidenum')
      .map((e) => textOf(child(e, 'a:t')))
      .join(''),
  )
}
it('D06 inspects the current slide number after a native start offset and multiple moves [cap:SL-09] [cap:CMD-DECK-SET-FOOTER]', () => {
  const file = shifted()
  const ask = { limit: 30, role: 'editor', after: undefined } as const
  const outline = read(file.deck, { ...ask, what: 'outline', place: 'Slide 1' })
  if (isRefusal(outline)) throw Error(outline.message)
  const at = outline.outline?.find((e) => e.title.startsWith('slide number,'))
  if (!at) throw Error('Missing counter')
  const value = read(file.deck, { ...ask, what: 'content', place: at.id })
  if (isRefusal(value)) throw Error(value.message)
  expect(value.text?.[0]?.text).toBe('25')
  expect(numbers(file.deck)).toEqual(['25', '26', '27'])
})
it('D06 replaces an imported start without rewriting the closing slide label [cap:SL-09] [cap:CMD-DECK-SET-SLIDE-NUMBERS]', () => {
  const file = shifted()
  const changed = file.tries({ edit: 'setSlideNumbers', start: 0 })
  expect(changed).not.toHaveProperty('refused')
  if (isRefusal(changed)) throw Error(changed.message)
  expect(numbers(file.deck)).toEqual(['0', '1', '2'])
  file.shared.takeBack(changed)
  expect(numbers(file.deck)).toEqual(['25', '26', '27'])
})

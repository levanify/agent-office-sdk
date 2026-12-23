import { child, everyElement, readXml, textOf, type Element } from '@office/ooxml'
import { expect, it } from 'vitest'
import { differences, openSnapshot } from '@office/deck'
import { slideText } from './known-decks.ts'
import { TryDeck, asFile } from './try-deck.ts'

function fields(tree: Element) {
  return [...everyElement(tree)]
    .filter((node) => node.name === 'a:fld' && node.attributes['type'] === 'slidenum')
    .map((node) => textOf(child(node, 'a:t')))
}

it('D06 A04 saves the same current slide field after a peer inserts before an addressed slide [cap:SL-09] [cap:CMD-DECK-SET-SLIDE-NUMBERS]', () => {
  const author = new TryDeck()
  author.does({ edit: 'addSlide', layout: 'Title Only', title: 'Budget', where: 'end' })
  const peer = new TryDeck(author.save(), { names: 'peer' })
  const plan = author.does({ edit: 'setSlideNumbers', slides: ['Slide 1'], start: 5, format: 'Page {n}' })
  peer.does({ edit: 'addSlide', layout: 'Blank', where: 'start' })
  const before = peer.save()
  const arrived = peer.shared.accept(plan.edits, { now: '2026-12-19T09:00:00', fresh: 'no' })
  if ('refusal' in arrived) throw Error(arrived.refusal.message)
  const saved = peer.save()
  const copy = new TryDeck(saved)
  const slide = copy.deck.slides[1]
  if (!slide) throw Error('Missing numbered slide')
  const tree = copy.deck.tree(slide.path)
  if (!tree) throw Error('Missing numbered slide body')
  expect(fields(readXml(slideText(asFile(copy.deck), 2)))).toEqual(['6'])
  expect(fields(tree)).toEqual(['6'])
  expect(copy.save()).toEqual(saved)
  peer.shared.takeBack(arrived)
  expect(peer.save()).toEqual(before)
  peer.shared.replay(arrived)
  expect(peer.save()).toEqual(saved)
})

it('D06 A04 names no difference between a live deck and its saved copy after the slide order changes its numbers [cap:SL-09]', () => {
  const author = new TryDeck()
  author.does({ edit: 'addSlide', layout: 'Title Only', title: 'Budget', where: 'end' })
  author.does({ edit: 'setSlideNumbers', format: 'Page {n}' })
  const before = openSnapshot(author.save())
  author.does({ edit: 'addSlide', layout: 'Blank', where: 'start' })
  expect(differences(author.deck, openSnapshot(author.save()))).toEqual([])
  expect(differences(before, author.deck).filter((d) => d.textAfter === 'Page 2')).toHaveLength(1)
})

import { notesOf, readDeck, saveSnapshot } from '@office/deck'
import { expect, it } from 'vitest'
import { asFile, filled, TryDeck } from './try-deck.ts'

it('D11 restores the original imported notes snapshot after a speaker revises one word and undoes it [cap:SL-14] [cap:CMD-DECK-REPLACE-TEXT]', () => {
  const file = new TryDeck(saveSnapshot(readDeck(asFile(filled().deck)).deck))
  const body = () => notesOf(file.deck, file.deck.slides[0]?.path ?? '')
  const before = file.save(),
    presentation = asFile(file.deck)
  expect(body()).toBe('Say this slowly')
  const change = file.does({ edit: 'setNotes', slide: 'Slide 1', part: { find: 'slowly' }, text: 'quickly' })
  expect(body()).toBe('Say this quickly')
  const changed = file.save()
  file.shared.takeBack(change)
  expect(body()).toBe('Say this slowly')
  expect(asFile(file.deck)).toEqual(presentation)
  expect(Buffer.from(file.save()).equals(before)).toBe(true)
  file.shared.replay(change)
  expect(file.save()).toEqual(changed)
})

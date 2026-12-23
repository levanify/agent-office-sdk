import { notesOf, readDeck, saveSnapshot } from '@office/deck'
import { checkPackage, OfficePackage, textOfBytes } from '@office/ooxml'
import { expect, it } from 'vitest'
import { asFile, filled, reopened, TryDeck } from './try-deck.ts'

const said = 'First, thank everybody.\n\nThen:\n\tshow the chart & wait <10 seconds>\nEnd.'
const imported = (): TryDeck => {
  const file = filled()
  file.does({ edit: 'setNotes', slide: 'Slide 1', text: said })
  return new TryDeck(saveSnapshot(readDeck(asFile(file.deck)).deck))
}
const slideOne = (bytes: Uint8Array): string => {
  const path = readDeck(bytes).deck.slides[0]?.path ?? ''
  return textOfBytes(OfficePackage.open(bytes).bytes(path) ?? new Uint8Array())
}

it('D11 stores imported multiline notes exactly as before after a word in them is revised and taken back [cap:SL-57]', () => {
  const file = imported(),
    before = file.save(),
    revised = file.does({ edit: 'setNotes', slide: 'Slide 1', part: { find: 'everybody' }, text: 'the team' })
  expect(notesOf(file.deck, file.deck.slides[0]?.path ?? '')).toContain('thank the team.')
  file.shared.takeBack(revised)
  const again = reopened(file.deck)
  expect(notesOf(again, again.slides[0]?.path ?? '')).toBe(said)
  expect(Buffer.from(file.save()).equals(before)).toBe(true)
})
it('D11 D12 writes a transition with its speed and time to PowerPoint and keeps them when the title changes [cap:SL-58]', () => {
  const file = imported()
  file.tries({ edit: 'setSlide', slide: 'Slide 1', transition: 'push', transitionSpeed: 'slow', advanceMs: 2750 })
  const first = /<p:transition[^]*<\/p:transition>/.exec(slideOne(asFile(file.deck)))?.[0] ?? 'no transition'
  expect(first).toMatch(/spd="slow"[^]*<p:push/)
  expect(first).toContain('advTm="2750"')
  const next = new TryDeck(saveSnapshot(readDeck(asFile(file.deck)).deck))
  next.does({ edit: 'setText', at: 'Slide 1/Title 1', text: 'Changed' })
  const saved = asFile(reopened(next.deck))
  expect(slideOne(saved)).toContain('Changed')
  expect(slideOne(saved)).toContain(first)
  expect(checkPackage(OfficePackage.open(saved))).toEqual([])
})

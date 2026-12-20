import { expect, test } from 'vitest'
import { checkPackage, OfficePackage, unpackFiles } from '@office/ooxml'
import { readDeck } from '../file/read-deck.ts'
import { deck as deckType } from '../public.ts'
import { comparedWith, givenFrom, uploadsOf } from './made-upload.ts'
import { rewrittenByOffice } from './rewritten-by-office.ts'

const { liveDeck, madeDeck, takenOver } = uploadsOf(deckType)
test('F11 the rewritten file that plays Office in these tests is a sound file with other names, numbers and runs', () => {
  const { gave } = madeDeck(), came = rewrittenByOffice(gave, { renumbers: true }), { deck } = readDeck(came)
  expect(checkPackage(OfficePackage.open(came))).toEqual([])
  expect(deck.slides.length).toBe(readDeck(gave).deck.slides.length)
  expect([...unpackFiles(came).keys()].some((path) => path.startsWith('customXml/'))).toBe(false)
  expect(came).not.toEqual(gave)
})

test('F11 the same bytes again give nothing to take over', () => {
  const upload = madeDeck()
  expect(comparedWith(upload, upload.gave)).toEqual({ edits: [], asks: [], twins: [], notes: [] })
})
test.each([false, true])('F11 opening and saving in PowerPoint without a change gives no edits, also with other shape numbers: %s', (renumbers) => {
  const upload = madeDeck(), taken = takenOver(upload, rewrittenByOffice(upload.gave, { renumbers }))
  expect(taken.said).toEqual({ edits: [], asks: [], twins: [], notes: [] })
})
test('F11 a clean copy that PowerPoint saved again deletes nothing that the clean copy left out', () => {
  const live = liveDeck().does({ edit: 'addComment', at: 'Slide 1/Title 1', text: 'Really?' }, { edit: 'linkTo', at: 'Slide 1/Title 1', part: { find: '12%' }, artifact: 'a_1', address: 'Model!C12' }, { edit: 'setSlide', slide: 'Slide 3', hidden: true })
  const upload = givenFrom(live, 'clean'), taken = takenOver(upload, rewrittenByOffice(upload.gave, { renumbers: true }))
  expect(taken.said).toEqual({ edits: [], asks: [], twins: [], notes: [] })
})

test('D12 F11 a timed slide keeps its native transition after a clean download, reload and timer removal', () => {
  const live = liveDeck().does({ edit: 'setSlide', slide: 'Slide 1', advanceMs: 2750, transition: 'fade', transitionSpeed: 'slow' })
  const timed = givenFrom(live, 'clean')
  const first = (bytes: Uint8Array) => {
    const { deck } = readDeck(bytes)
    expect(checkPackage(OfficePackage.open(bytes))).toEqual([])
    return JSON.stringify(deck.tree(deck.slides[0]?.path ?? ''))
  }
  expect(first(timed.gave)).toContain('"advTm":"2750"')
  expect(first(timed.gave)).toContain('p:fade')
  expect(comparedWith(timed, rewrittenByOffice(timed.gave, { renumbers: true }))).toMatchObject({ edits: [], asks: [] })
  const manual = first(givenFrom(live.does({ edit: 'setSlide', slide: 'Slide 1', advanceMs: null })).gave)
  expect(manual).not.toContain('advTm')
  expect(manual).toContain('p:fade')
  expect(manual).toContain('"spd":"slow"')
})

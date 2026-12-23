import { isRefusal } from '@office/core'
import { read, readDeck, saveSnapshot, type DeckReader } from '@office/deck'
import { OfficePackage } from '@office/ooxml'
import { expect, it } from 'vitest'
import { asFile, changedFile, TryDeck } from './try-deck.ts'

function setup() {
  const deck = new TryDeck()
  for (let i = 0; i < 4; i++) deck.does({ edit: 'addSlide', layout: 'Blank', where: 'end' })
  return deck
}
const settings = (deck: DeckReader): string | undefined => {
  const file = OfficePackage.open(asFile(deck))
  const part = file.relations('ppt/presentation.xml').find((r) => r.type.endsWith('/presProps'))?.target
  return part === undefined ? undefined : /<p:showPr.*<\/p:showPr>|<p:showPr[^>]*\/>/s.exec(file.text(part) ?? '')?.[0]
}
const reopened = (deck: DeckReader): DeckReader => readDeck(asFile(deck)).deck
function about(deck: DeckReader): string {
  const found = read(deck, { what: 'outline', role: 'editor', place: undefined, after: undefined, limit: 100 })
  return isRefusal(found) ? found.message : (found.outline?.at(-1)?.title ?? '')
}
it('D12 D06 saves the native show loop and slide range, says them after reopening and restores the file on undo [cap:SL-50] [cap:CMD-DECK-SET-SHOW]', () => {
  const deck = setup(),
    before = deck.save()
  const set = deck.tries({ edit: 'setShow', loop: true, slides: { from: 2, to: 3 } })
  expect(isRefusal(set)).toBe(false)
  if (isRefusal(set)) return
  expect(settings(deck.deck)).toMatch(/^<p:showPr[^>]* loop="1"/)
  expect(settings(deck.deck)).toContain('<p:sldRg st="2" end="3"/>')
  expect(about(reopened(deck.deck))).toContain('The show repeats slides 2 to 3')
  const single = deck.does({ edit: 'setShow', loop: false })
  expect(settings(deck.deck)).not.toContain('loop="1"')
  expect(about(reopened(deck.deck))).toContain('The show has slides 2 to 3')
  deck.does({ edit: 'setShow', slides: null, loop: true })
  expect(settings(deck.deck)).not.toContain('p:sldRg')
  expect(about(reopened(deck.deck))).toMatch(/The show repeats$/)
  const other = setup()
  other.shared.replay(set)
  other.shared.replay(single)
  expect(about(other.deck)).toContain('The show has slides 2 to 3')
  other.shared.takeBack(single)
  other.shared.takeBack(set)
  expect(other.save()).toEqual(before)
  expect(about(other.deck)).not.toContain('The show')
})
it('D12 D06 keeps imported kiosk mode, pen colour and other presentation settings when the loop or range changes [cap:SL-50] [cap:CMD-DECK-SET-SHOW]', () => {
  const made = setup()
  const first = made.tries({ edit: 'setShow', loop: true, slides: { from: 1, to: 2 } })
  expect(isRefusal(first)).toBe(false)
  const pen = '<p:penClr><a:srgbClr val="00FF00"/></p:penClr>'
  const file = changedFile(asFile(made.deck), (path, text) =>
    /presProps/i.test(path)
      ? text
          .replace(/<p:showPr[^>]*>/, (tag) => `${tag.replace('>', ' showNarration="1">')}<p:kiosk restart="60000"/>`)
          .replace('</p:showPr>', `${pen}</p:showPr><p:clrMru><a:srgbClr val="123456"/></p:clrMru>`)
      : text,
  )
  const deck = new TryDeck(saveSnapshot(readDeck(file).deck))
  deck.does({ edit: 'setShow', slides: { from: 3, to: 4 } })
  const after = settings(deck.deck) ?? ''
  expect(after).toContain('showNarration="1"')
  expect(after).toContain('loop="1"')
  expect(after.replace(/^<p:showPr[^>]*>/, '')).toBe(
    `<p:kiosk restart="60000"/><p:sldRg st="3" end="4"/>${pen}</p:showPr>`,
  )
  deck.does({ edit: 'setShow', slides: null })
  expect((settings(deck.deck) ?? '').replace(/^<p:showPr[^>]*>/, '')).toBe(
    `<p:kiosk restart="60000"/><p:sldAll/>${pen}</p:showPr>`,
  )
})
it('D12 D06 refuses a reversed, missing or wholly hidden range and an empty request without changing the deck [cap:SL-50] [cap:CMD-DECK-SET-SHOW]', () => {
  const deck = setup()
  expect(isRefusal(deck.tries({ edit: 'setShow', slides: { from: 1, to: 4 } }))).toBe(false)
  deck.does({ edit: 'setSlide', slide: 'Slide 2', hidden: true })
  const before = deck.save()
  for (const slides of [
    { from: 3, to: 2 },
    { from: 4, to: 5 },
    { from: 2, to: 2 },
    { from: 0, to: 2 },
    { from: 1.5, to: 2 },
  ])
    expect([slides, isRefusal(deck.tries({ edit: 'setShow', slides }))]).toEqual([slides, true])
  expect(deck.tries({ edit: 'setShow' })).toHaveProperty('refused', 'invalid')
  expect(deck.save()).toEqual(before)
})

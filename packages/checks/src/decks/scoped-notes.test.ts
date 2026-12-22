import { isRefusal } from '@office/core'
import { notesOf, readDeck, saveSnapshot, type DeckReader } from '@office/deck'
import { checkPackage, child, everyElement, OfficePackage, textOf } from '@office/ooxml'
import { expect, it } from 'vitest'
import { asFile, changedFile, filled, reopened, TryDeck } from './try-deck.ts'

const ask = { edit: 'replaceText', find: 'open gate', replacement: 'close door', wholeWords: true, matchCase: false }
const here = 'Slide 3/Oval 2'
function fixture() {
  const file = filled()
  file.does(
    { edit: 'setText', at: here, text: 'Open gate. Open gate!' },
    { edit: 'setTextStyle', at: here, part: { from: 5, to: 9 }, style: { bold: true } },
    { edit: 'setText', at: 'Slide 2/Table 2/B2', text: 'Open gate' },
    { edit: 'setText', at: 'Slide 1/Title 1', text: 'Open gate' },
    { edit: 'setNotes', slide: 'Slide 1', text: 'Open gate' },
    { edit: 'setNotes', slide: 'Slide 3', text: 'Open gate\nOpen gateway\nOpen gate.' },
  )
  const bytes = changedFile(asFile(file.deck), (path, xml) =>
    path === file.deck.related(file.deck.slides[2]?.path ?? '', 'notesSlide')
      ? xml.replace('<a:t>Open gate</a:t>', '<a:t>Open </a:t></a:r><a:r><a:rPr lang="en-US" i="1"/><a:t>gate</a:t>')
      : xml,
  )
  expect(checkPackage(OfficePackage.open(bytes))).toEqual([])
  return new TryDeck(saveSnapshot(readDeck(bytes).deck))
}
function current(deck: DeckReader) {
  const slide = (n: number) => deck.slides[n - 1]?.path ?? ''
  const runs = (path: string) => {
    const tree = deck.tree(path)
    if (!tree) throw Error('Missing slide part')
    return [...everyElement(tree)].filter((e) => e.name === 'a:r')
  }
  const words = (n: number) => runs(slide(n)).map(textOf).join('')
  const shape = runs(slide(3))
  const notes = runs(deck.related(slide(3), 'notesSlide') ?? '')
  return [
    words(1).includes('Open gate'),
    notesOf(deck, slide(1)),
    words(2).includes('close door'),
    words(3).includes('close door. close door!'),
    notesOf(deck, slide(3)),
    shape.filter((r) => child(r, 'a:rPr')?.attributes['b'] === '1').map(textOf),
    notes.filter((r) => child(r, 'a:rPr')?.attributes['i'] === '1').map(textOf),
  ]
}
it('D07 replaces grouped and cell phrases plus opted-in notes in the named slides and preserves rich runs on reopen [cap:SL-14] [cap:CMD-DECK-REPLACE-TEXT]', () => {
  const file = fixture()
  const before = file.save()
  const original = [true, 'Open gate', false, false, 'Open gate\nOpen gateway\nOpen gate.', ['gate'], ['gate']]
  expect(current(file.deck)).toEqual(original)
  const result = file.tries({ ...ask, includeNotes: true, in: ['Slide 2', file.deck.slides[2]?.id] })
  expect(result).not.toHaveProperty('refused')
  if (isRefusal(result)) throw Error(result.message)
  const changed = [true, 'Open gate', true, true, 'close door\nOpen gateway\nclose door.', ['door'], ['door']]
  expect(current(file.deck)).toEqual(changed)
  expect(checkPackage(OfficePackage.open(asFile(file.deck)))).toEqual([])
  expect(current(reopened(file.deck))).toEqual(changed)
  file.shared.takeBack(result)
  expect(file.save()).toEqual(before)
  expect(current(reopened(file.deck))).toEqual(original)
  file.shared.replay(result)
  expect(current(reopened(file.deck))).toEqual(changed)
})
it('D07 refuses a shape address as slide scope instead of silently replacing the whole slide [cap:SL-14] [cap:CMD-DECK-REPLACE-TEXT]', () => {
  const file = fixture()
  const before = file.save()
  expect(file.tries({ ...ask, in: ['Slide 3/Rectangle 3'] })).toMatchObject({ refused: 'invalid' })
  expect(file.save()).toEqual(before)
})

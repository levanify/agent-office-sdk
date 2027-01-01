import { Schema } from 'effect'
import { isRefusal } from '@office/core'
import { notesOf, read, readDeck, saveSnapshot, type DeckReader } from '@office/deck'
import { child, childrenOf, everyElement, readXml, textOf } from '@office/ooxml'
import { expect, it } from 'vitest'
import { slideText, withSlide } from './known-decks.ts'
import { asFile, reopened, TryDeck } from './try-deck.ts'

const at = 'Slide 1/Title 1'
function imported() {
  const source = new TryDeck()
  source.does(
    { edit: 'addSlide', layout: 'Title Only', where: 'end', title: 'Q1 East', notes: 'Hidden coaching' },
    {
      edit: 'setTextStyle',
      at,
      part: { find: 'Q1' },
      style: { bold: true, size: 28, font: 'heading', colour: { theme: 'accent3' } },
    },
    {
      edit: 'setTextStyle',
      at,
      part: { find: ' East' },
      style: { italic: true, highlight: '#FEEDBA', font: 'Arial', spacing: 1.25 },
    },
    { edit: 'setParagraphStyle', at, style: { align: 'centre', spaceAfter: 8, indent: 24, hanging: 6 } },
  )
  const bytes = withSlide(asFile(source.deck), 1, (xml) => xml.replace('i="1"', 'i="1" kern="1350"'))
  return new TryDeck(saveSnapshot(readDeck(bytes).deck))
}
function title(deck: DeckReader) {
  const first = [...everyElement(readXml(slideText(asFile(deck), 1)))].find((e) => e.name === 'p:txBody')
  return childrenOf(first, 'a:p').map((p) => ({
    paragraph: child(p, 'a:pPr'),
    runs: childrenOf(p, 'a:r').map((r) => ({ text: textOf(child(r, 'a:t')), properties: child(r, 'a:rPr') })),
  }))
}
it('D07 replaces both words of a returned title without flattening the second style or paragraph [cap:SL-10] [cap:CMD-DECK-SET-TEXT] [cap:CMD-DECK-SET-TEXT-STYLE]', () => {
  const file = imported()
  const before = title(file.deck)
  expect(before[0]?.runs.map((r) => r.text)).toEqual(['Q1', ' East'])
  expect(before[0]?.runs[1]?.properties?.attributes['kern']).toBe('1350')
  const changed = file.does({ edit: 'setText', at, part: { find: 'Q1 East' }, text: 'FY25 Europe' })
  const after = title(reopened(file.deck))
  expect(after[0]?.runs.map((r) => r.text)).toEqual(['FY25', ' Europe'])
  expect(after[0]?.runs.map((r) => r.properties)).toEqual(before[0]?.runs.map((r) => r.properties))
  expect(after[0]?.paragraph).toEqual(before[0]?.paragraph)
  expect(notesOf(file.deck, file.deck.slides[0]?.path ?? '')).toBe('Hidden coaching')
  file.shared.takeBack(changed)
  expect(title(file.deck)).toEqual(before)
  file.does({ edit: 'setText', at, text: 'FY25 Europe' })
  expect(title(reopened(file.deck))).toEqual(after)
})
it('D07 maps each selected line to its own paragraph settings and keeps combined signs intact [cap:SL-10] [cap:CMD-DECK-SET-TEXT]', () => {
  const file = new TryDeck()
  file.does(
    { edit: 'addSlide', layout: 'Title Only', where: 'end', title: 'AB\nSouth' },
    { edit: 'setTextStyle', at, part: { find: 'A' }, style: { bold: true } },
    { edit: 'setTextStyle', at, part: { find: 'B' }, style: { italic: true } },
    { edit: 'setParagraphStyle', at, part: { paragraphs: [2] }, style: { align: 'right', spaceBefore: 5 } },
  )
  const before = title(file.deck)
  expect(before[1]?.paragraph?.attributes['algn']).toBe('r')
  file.does({ edit: 'setText', at, part: { paragraphs: [1, 2] }, text: '👩‍💻Q\nNorth' })
  const after = title(reopened(file.deck))
  expect(after[0]?.runs.map((r) => r.text)).toEqual(['👩‍💻', 'Q'])
  expect(after[0]?.runs.map((r) => r.properties)).toEqual(before[0]?.runs.map((r) => r.properties))
  expect(after[1]?.paragraph).toEqual(before[1]?.paragraph)
})
it('D07 pages through the direct text styles of a returned title without revealing presenter notes [cap:SL-10] [cap:CMD-DECK-SET-TEXT-STYLE]', () => {
  const file = imported()
  const ask = { what: 'object', place: 'Text format of ' + at, role: 'viewer', limit: 1 } as const
  const first = read(file.deck, { ...ask, after: undefined })
  expect(first).toMatchObject({ objects: [{ kind: 'textRun', place: at }], next: '1' })
  if (isRefusal(first)) throw Error(first.message)
  const last = read(file.deck, { ...ask, after: first.next })
  if (isRefusal(last)) throw Error(last.message)
  expect(last.next).toBeUndefined()
  expect(
    Schema.decodeUnknownSync(Schema.Record(Schema.String, Schema.Unknown))(
      JSON.parse(first.objects?.[0]?.text ?? 'null'),
    ),
  ).toMatchObject({
    text: 'Q1',
    from: 0,
    to: 2,
    paragraph: 1,
    style: { bold: true, size: 28, font: 'heading', colour: { theme: 'accent3' } },
    paragraphStyle: { align: 'centre', spaceAfter: 8, indent: 24, hanging: 6 },
  })
  expect(
    Schema.decodeUnknownSync(Schema.Record(Schema.String, Schema.Unknown))(
      JSON.parse(last.objects?.[0]?.text ?? 'null'),
    ),
  ).toMatchObject({
    text: ' East',
    from: 2,
    to: 7,
    style: { italic: true, highlight: '#FEEDBA', font: 'Arial', spacing: 1.25 },
  })
  expect(JSON.stringify([first, last])).not.toContain('Hidden coaching')
  expect(read(file.deck, { ...ask, place: 'Text format of Slide 1/notes', after: undefined })).toMatchObject({
    refused: 'invalid',
  })
})

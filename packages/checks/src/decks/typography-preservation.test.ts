import { isRefusal } from '@office/core'
import { read, readDeck, saveSnapshot, writeDeck, type DeckReader } from '@office/deck'
import { checkPackage, child, everyElement, OfficePackage, readXml, textOf } from '@office/ooxml'
import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { slideText } from './known-decks.ts'
import { asFile, filled, TryDeck } from './try-deck.ts'

function textRuns(deck: DeckReader, at: string) {
  const reply = read(deck, {
    what: 'object',
    place: 'Text format of ' + at,
    role: 'editor',
    limit: 100,
    after: undefined,
  })
  if (isRefusal(reply)) throw Error(reply.message)
  return (
    reply.objects?.map((e) =>
      Schema.decodeUnknownSync(
        Schema.Struct({
          from: Schema.Finite,
          to: Schema.Finite,
          text: Schema.String,
          style: Schema.Record(Schema.String, Schema.Unknown),
          kind: Schema.String,
        }),
      )(JSON.parse(e.text)),
    ) ?? []
  )
}
it('D07 restores explicit styles within a returned table cell and keeps adjacent cells intact [cap:SL-10] [cap:CMD-DECK-SET-TEXT] [cap:CMD-DECK-SET-TEXT-STYLE]', () => {
  const source = filled()
  const at = 'Slide 2/Table 2/B1'
  const first = {
    font: 'body',
    bold: false,
    underline: true,
    colour: { theme: 'dark1', lighter: 0.2, darker: 0.35, opacity: 0.8 },
  }
  const second = {
    italic: true,
    raised: 'super',
    capitals: 'small',
    strike: true,
    spacing: 0.75,
    colour: { fixed: '#1049AB', opacity: 0.55 },
  }
  source.does({
    edit: 'setText',
    at,
    text: [
      { text: 'East', style: first },
      { text: ' sales', style: second },
    ],
  })
  const file = new TryDeck(saveSnapshot(readDeck(asFile(source.deck)).deck))
  const neighbour = textRuns(file.deck, 'Slide 2/Table 2/C1')
  const before = textRuns(file.deck, at)
  expect(before).toMatchObject([
    { text: 'East', style: first },
    { text: ' sales', style: second },
  ])
  const change = file.does({ edit: 'setText', at, part: { from: 0, to: 10 }, text: 'NW operating' })
  for (const copy of ['full', 'clean'] as const) {
    const bytes = writeDeck(file.deck, { copy }).bytes
    expect(checkPackage(OfficePackage.open(bytes))).toEqual([])
    const again = readDeck(bytes).deck
    expect(textRuns(again, at)).toMatchObject([
      { text: 'NW', from: 0, to: 2, style: first },
      { text: ' operating', from: 2, to: 12, style: second },
    ])
    expect(textRuns(again, 'Slide 2/Table 2/C1')).toEqual(neighbour)
  }
  file.shared.takeBack(change)
  expect(textRuns(file.deck, at)).toEqual(before)
})
it('D07 edits between a hyperlink and a linked number without exposing or removing either target [cap:SL-10] [cap:CMD-DECK-SET-TEXT] [cap:CMD-DECK-SET-TEXT-STYLE]', () => {
  const source = filled()
  const at = 'Slide 1/Title 1'
  source.does(
    {
      edit: 'setText',
      at,
      text: [
        { text: 'Details ' },
        { text: 'X', style: { bold: true } },
        { text: 'Y', style: { italic: true } },
        { text: ' ' },
        { linked: { artifact: 'a_1', address: 'Model!C12' } },
      ],
    },
    {
      edit: 'setHyperlink',
      at,
      part: { find: 'Details' },
      to: 'https://example.com/review',
      tip: 'Private destination',
    },
  )
  const file = new TryDeck(saveSnapshot(readDeck(asFile(source.deck)).deck))
  const before = asFile(file.deck)
  const links = file.deck.margin.links
  expect(links).toHaveLength(1)
  const change = file.does({
    edit: 'setText',
    at,
    part: { find: 'XY' },
    text: [
      { text: 'e\u0301', style: { bold: false } },
      { text: 'A', style: { underline: true } },
    ],
  })
  const runs = textRuns(file.deck, at)
  expect(runs.find((r) => r.text === 'e\u0301')).toMatchObject({ from: 8, to: 10, style: { bold: false } })
  expect(runs.find((r) => r.text === 'A')).toMatchObject({ from: 10, to: 11, style: { italic: true, underline: true } })
  expect(runs.at(-1)).toMatchObject({ kind: 'field', text: '48.2' })
  const xml = readXml(slideText(asFile(file.deck), 1))
  const linked = [...everyElement(xml)].filter(
    (r) => r.name === 'a:r' && child(child(r, 'a:rPr'), 'a:hlinkClick') !== undefined,
  )
  expect(linked.map((r) => textOf(child(r, 'a:t')))).toEqual(['Details'])
  expect(file.deck.margin.links).toEqual(links)
  const info = read(file.deck, {
    what: 'object',
    place: 'Text format of ' + at,
    role: 'viewer',
    after: undefined,
    limit: 30,
  })
  expect(isRefusal(info)).toBe(false)
  expect(JSON.stringify(info)).not.toMatch(/https|Private destination|Model!|a_1|r:id/)
  expect(file.tries({ edit: 'setText', at, text: 'Replace all' })).toMatchObject({ refused: 'invalid' })
  file.shared.takeBack(change)
  expect(slideText(asFile(file.deck), 1)).toEqual(slideText(before, 1))
})

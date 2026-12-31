import { isRefusal } from '@office/core'
import { read, readDeck, saveSnapshot, type DeckReader } from '@office/deck'
import { child, childrenOf, everyElement, readXml, textOf } from '@office/ooxml'
import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { slideText } from './known-decks.ts'
import { asFile, changedFile, reopened, TryDeck } from './try-deck.ts'

const at = 'Slide 1/Content Placeholder 2'
function numbered() {
  const source = new TryDeck()
  source.does(
    { edit: 'addSlide', layout: 'Title and Content', where: 'end', title: 'Agenda', texts: ['One\nTwo\nThree\nFour'] },
    { edit: 'setTextStyle', at, part: { find: 'Two' }, style: { italic: true } },
    { edit: 'setParagraphStyle', at, part: { paragraphs: [2, 3] }, style: { level: 2 } },
  )
  const bytes = changedFile(asFile(source.deck), (path, xml) => {
    if (!path.startsWith('ppt/slideMasters/') || !path.endsWith('.xml')) return xml
    let number = 0
    return xml.replace(/<a:buChar [^>]+\/>/g, (original) => {
      number++
      return number === 1
        ? '<a:buAutoNum type="arabicPeriod" startAt="3"/>'
        : number === 2
          ? '<a:buAutoNum type="alphaLcParenR" startAt="1"/>'
          : original
    })
  })
  const file = new TryDeck(saveSnapshot(readDeck(bytes).deck))
  expect(file.names(1)).toContain('Content Placeholder 2')
  const master = file.deck.related(
    file.deck.related(file.deck.slides[0]?.path ?? '', 'slideLayout') ?? '',
    'slideMaster',
  )
  expect(
    [...everyElement(file.deck.tree(master ?? '') ?? readXml('<none/>'))]
      .filter((e) => e.name === 'a:buAutoNum')
      .map((e) => e.attributes['type']),
  ).toEqual(['arabicPeriod', 'alphaLcParenR'])
  return file
}
function rows(deck: DeckReader) {
  const result = read(deck, {
    what: 'object',
    place: 'Text format of ' + at,
    role: 'editor',
    limit: 20,
    after: undefined,
  })
  if (isRefusal(result)) throw Error(result.message)
  return (
    result.objects?.map((e) =>
      Schema.decodeUnknownSync(Schema.Record(Schema.String, Schema.Unknown))(JSON.parse(e.text)),
    ) ?? []
  )
}
function paragraphs(deck: DeckReader) {
  const slide = readXml(slideText(asFile(deck), 1))
  const body = [...everyElement(slide)].find((e) => e.name === 'p:txBody' && textOf(e).includes('Four'))
  return childrenOf(body, 'a:p')
}
it('D07 inspects selected hanging indents, exact line spacing and inherited list markers after a level change [cap:SL-11] [cap:SL-12] [cap:CMD-DECK-SET-PARAGRAPH-STYLE]', () => {
  const file = numbered()
  const style = { indent: 48, hanging: 17, align: 'left', spaceBefore: 4, spaceAfter: 8, lineSpacing: { points: 26 } }
  const before = paragraphs(file.deck)
  file.does({ edit: 'setParagraphStyle', at, part: { paragraphs: [2, 3] }, style })
  const saved = reopened(file.deck)
  const after = paragraphs(saved)
  expect([after[0], after[3]]).toEqual([before[0], before[3]])
  expect(after.slice(1, 3).map((p) => child(p, 'a:pPr')?.attributes['indent'])).toEqual(['-215900', '-215900'])
  expect(rows(saved)).toMatchObject([
    { text: 'One', display: { level: 1, marker: '3.' } },
    { text: 'Two', paragraphStyle: style, display: { level: 2, marker: 'a)', indent: 48, hanging: 17 } },
    { text: 'Three', paragraphStyle: style, display: { level: 2, marker: 'b)', indent: 48, hanging: 17 } },
    { text: 'Four', display: { level: 1, marker: '4.' } },
  ])
  file.does({
    edit: 'setParagraphStyle',
    at,
    part: { find: 'Three' },
    style: { level: 1, indent: null, hanging: null },
  })
  expect(rows(reopened(file.deck)).map((r) => r['display'])).toMatchObject([
    { marker: '3.' },
    { marker: 'a)' },
    { marker: '4.' },
    { marker: '5.' },
  ])
})
it('D07 moves a numbered block with its native runs intact and renumbers at the destination [cap:SL-12] [cap:CMD-DECK-MOVE-PARAGRAPHS]', () => {
  const file = numbered()
  const before = paragraphs(file.deck)
  const moved = file.tries({ edit: 'moveParagraphs', at, paragraphs: [2, 3], to: 3 })
  expect(moved).not.toHaveProperty('refused')
  if (isRefusal(moved)) throw Error(moved.message)
  const saved = reopened(file.deck)
  expect(paragraphs(saved)).toEqual([before[0], before[3], before[1], before[2]])
  expect(rows(saved)).toMatchObject([
    { text: 'One', display: { marker: '3.' } },
    { text: 'Four', display: { marker: '4.' } },
    { text: 'Two', style: { italic: true }, display: { marker: 'a)' } },
    { text: 'Three', display: { marker: 'b)' } },
  ])
  file.shared.takeBack(moved)
  expect(paragraphs(file.deck)).toEqual(before)
})

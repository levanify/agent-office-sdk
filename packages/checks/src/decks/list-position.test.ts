import { readFile } from 'node:fs/promises'
import { deckPages, readDeck, saveSnapshot, writeDeck, type DeckReader } from '@office/deck'
import { loadFonts, type Instruction } from '@office/draw'
import { checkPackage, child, childrenOf, everyElement, OfficePackage, readXml, textOf } from '@office/ooxml'
import { expect, it } from 'vitest'
import { slideText, withSlide } from './known-decks.ts'
import { asFile, filled, TryDeck } from './try-deck.ts'

const at = 'Slide 1/Content Placeholder 2'
const folder = new URL('../../../draw/fonts/', import.meta.url)
const fonts = await loadFonts((file) => readFile(new URL(file, folder)))
const flat = (items: readonly Instruction[]): readonly Instruction[] =>
  items.flatMap((item) => ('inside' in item ? [item, ...flat(item.inside)] : [item]))
function glyphs(deck: DeckReader) {
  const page = deckPages(deck, fonts).page(0)
  const glyphs = flat(page?.instructions ?? []).flatMap((i) =>
    i.kind === 'glyphs' ? [{ text: i.text, x: i.glyphs[0]?.x ?? 0, y: i.glyphs[0]?.y ?? 0 }] : [],
  )
  const first = (text: string) => {
    const found = glyphs.find((g) => g.text === text)
    if (!found) throw Error('Missing ' + text + ' in ' + JSON.stringify(glyphs))
    return found
  }
  return { first, markers: glyphs.filter((g) => /^\d+\.$/.test(g.text)).map((g) => g.text) }
}
it('D07 positions hanging list markers and text relative to the shape through movement and export [cap:SL-11] [cap:SL-12] [cap:CMD-DECK-SET-PARAGRAPH-STYLE] [cap:CMD-DECK-MOVE-PARAGRAPHS]', () => {
  const file = new TryDeck()
  file.does(
    { edit: 'addSlide', layout: 'Title and Content', where: 'end', title: 'Topics', texts: ['One\nTwo\nThree\nFour'] },
    { edit: 'setTextStyle', at, style: { size: 12 } },
    {
      edit: 'setParagraphStyle',
      at,
      style: {
        bullet: { numbers: '1.' },
        indent: 44,
        hanging: 24,
        spaceBefore: 0,
        spaceAfter: 0,
        lineSpacing: { points: 25 },
      },
    },
    {
      edit: 'setParagraphStyle',
      at,
      part: { paragraphs: [2, 3] },
      style: { indent: 58, hanging: 31, spaceBefore: 3, spaceAfter: 7 },
    },
  )
  const initial = glyphs(file.deck)
  expect(initial.markers).toEqual(['1.', '2.', '3.', '4.'])
  expect(initial.first('Two').x - initial.first('2.').x).toBeCloseTo(31, 2)
  expect(initial.first('Two').x - initial.first('One').x).toBeCloseTo(14, 2)
  expect(initial.first('Three').y - initial.first('Two').y).toBeCloseTo(35, 2)
  file.does(
    { edit: 'moveParagraphs', at, paragraphs: [2, 3], to: 3 },
    { edit: 'setPosition', shapes: [at], x: 45, y: 132 },
  )
  for (const copy of ['full', 'clean'] as const) {
    const bytes = writeDeck(file.deck, { copy }).bytes
    expect(checkPackage(OfficePackage.open(bytes))).toEqual([])
    const result = glyphs(readDeck(bytes).deck)
    expect(result.markers).toEqual(['1.', '2.', '3.', '4.'])
    expect(result.first('Two').x - result.first('3.').x).toBeCloseTo(31, 2)
    expect(result.first('Two').x - result.first('One').x).toBeCloseTo(14, 2)
    expect(result.first('Three').y - result.first('Two').y).toBeCloseTo(35, 2)
  }
})
it('D07 moves duplicate phrases as distinct linked paragraphs within a single table cell and preserves neighbouring cells [cap:SL-12] [cap:CMD-DECK-MOVE-PARAGRAPHS]', () => {
  const file = filled()
  const cell = 'Slide 2/Table 2/B1'
  file.does(
    { edit: 'setText', at: cell, text: 'Sales\nSales\nSource' },
    { edit: 'setHyperlink', at: cell, part: { find: 'Sales', which: 2 }, to: 'https://example.com/sales' },
    { edit: 'linkTo', at: cell, part: { find: 'Source' }, artifact: 'a_1', address: 'Model!A1' },
  )
  const cells = () =>
    [...everyElement(readXml(slideText(asFile(file.deck), 2)))]
      .filter((e) => e.name === 'a:tc')
      .map((e) => childrenOf(child(e, 'a:txBody'), 'a:p'))
  const before = cells(),
    parts = before[1] ?? []
  expect(parts.slice(0, 2).map(textOf)).toEqual(['Sales', 'Sales'])
  expect(parts[0]).not.toEqual(parts[1])
  expect(textOf(parts[2])).toBe('48.2')
  const links = file.deck.margin.links
  const step = file.does({ edit: 'moveParagraphs', at: cell, paragraphs: [2, 3], to: 1 })
  expect(cells()).toEqual([before[0], [parts[1], parts[2], parts[0]], ...before.slice(2)])
  expect(file.deck.margin.links).toEqual(links)
  file.shared.takeBack(step)
  expect(cells()).toEqual(before)
})
it('D07 refuses to shift targeted paragraph animations and refuses malformed ranges without mutation [cap:SL-12] [cap:CMD-DECK-MOVE-PARAGRAPHS]', () => {
  const source = filled()
  const number = source.shapes(1).find((s) => s.name === 'Content Placeholder 2')?.element
  const id = child(child(number, 'p:nvSpPr'), 'p:cNvPr')?.attributes['id']
  expect(id).toBeDefined()
  for (const range of ['p:pRg', 'p:charRg']) {
    const imported = withSlide(asFile(source.deck), 1, (xml) =>
      xml.replace(
        '</p:sld>',
        `<p:timing><p:tnLst><p:par><p:cTn id="1"><p:childTnLst><p:set><p:cBhvr><p:cTn id="2"/><p:tgtEl><p:spTgt spid="${id}"><p:txEl><${range} st="0" end="0"/></p:txEl></p:spTgt></p:tgtEl></p:cBhvr></p:set></p:childTnLst></p:cTn></p:par></p:tnLst></p:timing></p:sld>`,
      ),
    )
    const file = new TryDeck(saveSnapshot(readDeck(imported).deck))
    const before = file.save()
    const move = { edit: 'moveParagraphs', at, paragraphs: [2], to: 1 }
    expect(file.tries(move)).toMatchObject({ refused: 'unsupported' })
    for (const trial of [
      { to: 0 },
      { to: 2 },
      { to: 3 },
      { paragraphs: [] },
      { paragraphs: [1, 1] },
      { paragraphs: [1, 3] },
      { at: 'Slide 2/Table 2' },
    ])
      expect(file.tries({ ...move, ...trial })).toMatchObject({ refused: 'invalid' })
    expect(file.save()).toEqual(before)
  }
})

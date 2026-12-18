import { readFile } from 'node:fs/promises'
import { isRefusal } from '@office/core'
import { deckPages, pages, readDeck, textFits, writeDeck, type DeckReader } from '@office/deck'
import { loadFonts, type FontBook, type Instruction } from '@office/draw'
import { beforeAll, describe, expect, it } from 'vitest'
import { asFile, filled, TryDeck } from './try-deck.ts'
import { slideText, withSlide } from './known-decks.ts'

const start = filled().save(), fontFolder = new URL('../../../draw/fonts/', import.meta.url)
const flat = (all: readonly Instruction[]): readonly Instruction[] => all.flatMap((i) => ('inside' in i ? [i, ...flat(i.inside)] : [i]))
describe('drawing slides', () => {
  let fonts: FontBook
  beforeAll(async () => { fonts = await loadFonts((file) => readFile(new URL(file, fontFolder))) })
  const drawn = (deck: DeckReader, slide: number): readonly Instruction[] => flat(deckPages(deck, fonts).page(slide - 1)?.instructions ?? [])
  const letters = (deck: DeckReader, slide: number) => drawn(deck, slide).flatMap((i) => (i.kind === 'glyphs' ? [{ text: i.text, size: i.size, x: i.glyphs[0]?.x ?? 0 }] : []))

  it('R01 draws every slide in its size, and one slide when a place on it is named', () => {
    const { deck } = new TryDeck(start), all = deckPages(deck, fonts), one = pages(deck, 'Slide 2/Table 2', fonts)
    expect([all.count, all.page(0)?.width, all.page(0)?.height, all.page(3)]).toEqual([3, 960, 540, undefined])
    expect(isRefusal(one) ? one : [one.count, one.page(0)?.title]).toEqual([1, 'What we own'])
    expect(pages(deck, 'Slide 9', fonts)).toMatchObject({ refused: 'invalid' })
  })
  it('D02 shrinks a text that no longer fits after an edit, in the picture and in the saved file alike', () => {
    const file = new TryDeck(start), at = 'Slide 1/Content Placeholder 2', size = (deck: DeckReader): number => Math.max(...letters(deck, 1).filter((t) => t.text.includes('Line')).map((t) => t.size))
    file.does({ edit: 'setShapeStyle', shapes: [at], look: { textBox: { fit: 'shrink' } } }, { edit: 'setText', at, text: Array.from({ length: 8 }, (_, i) => `Line ${i}`).join('\n') })
    const few = size(file.deck)
    file.does({ edit: 'setText', at, text: Array.from({ length: 30 }, (_, i) => `Line ${i}`).join('\n') })
    const many = size(file.deck), fits = textFits(file.deck, fonts), saved = writeDeck(file.deck, { copy: 'full', fits }).bytes
    expect(many).toBeLessThan(few * 0.7)
    expect(slideText(saved, 1)).toMatch(/<a:normAutofit fontScale="\d+"/)
    expect(size(readDeck(saved).deck)).toBeCloseTo(many, 1)
    expect(slideText(saved, 1)).not.toContain('office:')
  })
  it('D02 lets a text box grow with its text, and saves the new height', () => {
    const file = new TryDeck(start)
    file.does({ edit: 'setText', at: 'Slide 3/TextBox 4', text: 'One\nTwo\nThree\nFour\nFive' })
    const [fit] = textFits(file.deck, fonts), saved = readDeck(writeDeck(file.deck, { copy: 'full', fits: textFits(file.deck, fonts) }).bytes).deck
    expect(fit?.position?.height).toBeGreaterThan(90)
    expect(textFits(saved, fonts)).toEqual([])
  })
  it('D05 says what it could not draw exactly', () => {
    const odd = withSlide(asFile(new TryDeck(start).deck), 3, (xml) => xml.replace('</p:spTree>', '<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="90" name="Odd"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/></p:xfrm><a:graphic><a:graphicData uri="urn:unknown"/></a:graphic></p:graphicFrame></p:spTree>'))
    expect(deckPages(readDeck(odd).deck, fonts).page(2)?.notExact.join(' ')).not.toBe('')
  })
  it('D01 puts a paragraph that runs from the right at the right side, and its bullet before it', () => {
    const file = new TryDeck(start), at = 'Slide 1/Content Placeholder 2'
    file.does({ edit: 'setText', at, text: '\u05E9\u05DC\u05D5\u05DD' })
    const turned = readDeck(withSlide(asFile(file.deck), 1, (xml) => xml.replace(/<a:p>(?=(?:(?!<a:p>).)*\u05E9)/, '<a:p><a:pPr algn="r" rtl="1"/>'))).deck
    const from = (deck: DeckReader): number => Math.min(...letters(deck, 1).filter((t) => /[\u05D0-\u05EA]/.test(t.text)).map((t) => t.x))
    expect(from(turned)).toBeGreaterThan(from(file.deck) + 300)
  })
  it('D04 draws each kind of shape on the place that it has in the file', () => {
    const file = new TryDeck()
    file.does({ edit: 'addSlide', layout: 'Blank', where: 'end' }, ...['rect', 'upArrow', 'star5', 'cloud', 'line'].map((kind, i) => ({ edit: 'addShape', slide: 'Slide 1', kind, position: { x: 100 * i, y: 50, width: 80, height: 60 }, ...(kind === 'line' ? {} : { look: { fill: '#FF0000' } }) })))
    const groups = deckPages(file.deck, fonts).page(0)?.instructions.filter((i) => i.kind === 'group') ?? []
    expect(groups.map((g) => [Math.round(g.matrix[4]), Math.round(g.matrix[5])]).slice(-5)).toEqual([[0, 50], [100, 50], [200, 50], [300, 50], [400, 50]])
    expect(deckPages(file.deck, fonts).page(0)?.notExact).toEqual([])
  })
  it('R05 draws a slide again in a few milliseconds after one letter', () => {
    const file = new TryDeck(start)
    drawn(file.deck, 1)
    const times = Array.from({ length: 20 }, (_, i) => { const from = performance.now(); file.does({ edit: 'setText', at: 'Slide 1/Title 1', text: `Revenue ${i}` }); drawn(file.deck, 1); return performance.now() - from }).sort((a, b) => a - b)
    expect(times[10]).toBeLessThan(50)
  })
  it('D04 draws the same from both ways in which Office writes a share of a hundred', () => {
    const shape = (share: (of: number) => string): string => `<p:sp><p:nvSpPr><p:cNvPr id="700" name="Shares"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="2540000" cy="1270000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:gradFill><a:gsLst><a:gs pos="${share(20)}"><a:schemeClr val="accent1"><a:lumMod val="${share(60)}"/><a:lumOff val="${share(40)}"/><a:alpha val="${share(50)}"/></a:schemeClr></a:gs><a:gs pos="${share(100)}"><a:srgbClr val="336699"><a:tint val="${share(30)}"/></a:srgbClr></a:gs></a:gsLst><a:path path="circle"><a:fillToRect l="${share(25)}" t="${share(75)}" r="${share(75)}" b="${share(25)}"/></a:path></a:gradFill></p:spPr><p:txBody><a:bodyPr><a:normAutofit fontScale="${share(70)}" lnSpcReduction="${share(10)}"/></a:bodyPr><a:lstStyle/><a:p><a:pPr><a:lnSpc><a:spcPct val="${share(150)}"/></a:lnSpc><a:buSzPct val="${share(80)}"/><a:buChar char="o"/></a:pPr><a:r><a:rPr lang="en-US" baseline="${share(30)}"/><a:t>Some words</a:t></a:r></a:p><a:p><a:r><a:t>More</a:t></a:r></a:p></p:txBody></p:sp>`
    const [whole, percent, plain] = [(n: number) => String(n * 1_000), (n: number) => `${n}%`, () => '0'].map((share) => drawn(readDeck(withSlide(asFile(new TryDeck(start).deck), 2, (xml) => xml.replace('</p:spTree>', `${shape(share)}</p:spTree>`))).deck, 2))
    expect(percent).toEqual(whole)
    expect(percent).not.toEqual(plain)
  })
})

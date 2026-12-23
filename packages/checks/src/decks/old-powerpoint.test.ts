import { readdirSync, readFileSync } from 'node:fs'
import { fileURLToPath } from 'node:url'
import { isRefusal } from '@office/core'
import { notesOf, openSnapshot, read, readOffice, saveSnapshot, shapesOn, type DeckReader } from '@office/deck'
import { checkPackage, OfficePackage } from '@office/ooxml'
import { describe, expect, it } from 'vitest'
import { boldRed, oldFile, olderFile } from './ppt-file.ts'
import { asFile, reopened, TryDeck } from './try-deck.ts'
import { slidesIn } from './public-decks.ts'

const saying = (part: string): unknown => expect.stringContaining(part)
const folder = fileURLToPath(new URL('../../../../reference/apache-poi/test-data/slideshow/', import.meta.url)),
  bytesOf = (name: string): Uint8Array => new Uint8Array(readFileSync(folder + name))
function opened(bytes: Uint8Array, name = 'Old.ppt'): { readonly deck: DeckReader; readonly notes: readonly string[] } {
  const arrived = readOffice(bytes, name)
  expect(isRefusal(arrived) ? arrived.message : 'opened', name).toBe('opened')
  if (isRefusal(arrived)) throw new Error(arrived.message)
  return { deck: openSnapshot(arrived.snapshot), notes: arrived.notes }
}
const wordsOf = (deck: DeckReader): readonly (readonly string[])[] =>
  deck.slides.map(({ id }) => {
    const part = read(deck, { what: 'content', place: id, role: 'editor', after: undefined, limit: 1_000 })
    if (isRefusal(part)) throw new Error(part.message)
    return (part.text ?? [])
      .filter((said) => said.kind !== 'speaker notes' && said.kind !== 'table' && !said.kind.startsWith('empty'))
      .map((said) => said.text.replace(/\s+/g, ' ').trim())
      .filter((said) => said !== '')
      .sort()
  })
const kindsOf = (deck: DeckReader): readonly (readonly string[])[] =>
  deck.slides.map((slide) => shapesOn(deck.tree(slide.path)).map((shape) => shape.kind))

describe('PowerPoint 97 to 2003', () => {
  it('F01 opens the slides of a PPT file with their words, places, looks, links and notes [cap:SL-55]', () => {
    const { deck, notes } = opened(
      oldFile({
        link: 'https://example.com/old',
        master: [
          { kind: 1, place: [288, 173, 5_472, 893], placeholder: 1, text: { type: 0, words: 'Master title' } },
          { kind: 1, place: [288, 1_008, 5_472, 3_859], placeholder: 2, text: { type: 1, words: 'Master body' } },
          { kind: 1, place: [0, 4_200, 5_760, 4_320], looks: [[0x181, 0x0000ff00]] },
        ],
        slides: [
          {
            notes: 'Say it slowly\rThen pause',
            boxes: [
              { kind: 1, place: [288, 173, 5_472, 893], placeholder: 0x0d, text: { type: 0, words: 'Old title' } },
              { kind: 1, place: [288, 1_008, 5_472, 3_859], placeholder: 0x0e, text: { type: 1, words: 'One\rTwo' } },
              {
                kind: 202,
                place: [576, 1_152, 1_728, 1_440],
                text: { type: 4, words: 'Red page', styles: boldRed(3, 5), link: [4, 8] },
              },
              { kind: 3, place: [2_880, 2_304, 3_456, 2_592], looks: [[0x181, 0x000000ff]] },
            ],
          },
          { hidden: true, boxes: [] },
        ],
      }),
    )
    expect(notes).toEqual(['This PowerPoint 97–2003 file was turned into a new deck. Download it as PPTX'])
    expect(deck).toMatchObject({ title: 'Old', size: { width: 720, height: 540 } })
    expect(wordsOf(deck)).toEqual([['Old title', 'One Two', 'Red page'], []])
    expect(deck.slides.map((s) => notesOf(deck, s.path))).toEqual(['Say it slowly\nThen pause', ''])
    const [first = '', second = ''] = slidesIn(asFile(deck), deck)
    expect(second).toContain(' show="0"')
    expect(first).toContain('<p:ph type="title"/>')
    expect(first).toMatch(/<a:rPr[^>]* sz="2800"[^>]* b="1"[^>]*><a:solidFill><a:srgbClr val="FF0000"\/>/)
    expect(first).toMatch(/<a:hlinkClick r:id="rId\d+"\/><\/a:rPr><a:t>page<\/a:t>/)
    expect(first).toMatch(
      /<a:off x="4572000" y="3657600"\/><a:ext cx="914400" cy="457200"\/><\/a:xfrm><a:prstGeom prst="ellipse">.*?<a:solidFill><a:srgbClr val="FF0000"\/>/,
    )
  })
  it('F04 says why it cannot open a PPT file that is locked, older than 1997 or damaged [cap:SL-55]', () => {
    const slides = [{ boxes: [] }],
      whole = oldFile({ slides }),
      said = (bytes: Uint8Array): unknown => readOffice(bytes, 'Old.ppt')
    expect(said(oldFile({ slides, password: true }))).toMatchObject({
      refused: 'invalid',
      message: saying('password'),
    })
    expect(said(olderFile())).toMatchObject({ refused: 'invalid', message: saying('PowerPoint 95') })
    for (let cut = 1_536; cut < whole.length - 4_096; cut += 509)
      expect(said(whole.slice(0, cut))).toMatchObject({ refused: 'invalid' })
    for (let at = 0; at < whole.length; at += 7) {
      const broken = whole.slice()
      broken[at] = (broken[at] ?? 0) ^ 0xff
      const arrived = readOffice(broken, 'Old.ppt')
      expect(isRefusal(arrived) ? arrived.refused : 'opened').toMatch(/^(invalid|opened)$/)
    }
  })
  it('F01 finds the same slides, words and pictures in a PPT and a PPTX of one public deck [cap:SL-55]', () => {
    const pair = (name: string) => [opened(bytesOf(`${name}.ppt`)).deck, opened(bytesOf(`${name}.pptx`)).deck] as const
    for (const name of ['SampleShow', 'alterman_security', 'table_test']) {
      const [old, now] = pair(name)
      expect(wordsOf(old), name).toEqual(wordsOf(now))
      expect(old.size, name).toEqual(now.size)
    }
    const [old, now] = pair('alterman_security')
    expect(kindsOf(old).map((k) => k.filter((kind) => kind === 'picture').length)).toEqual(
      kindsOf(now).map((k) => k.filter((kind) => kind === 'picture').length),
    )
    expect(old.slides.map((s) => notesOf(old, s.path))).toEqual(now.slides.map((s) => notesOf(now, s.path)))
  })
  it('F07 opens every public PPT file soundly, edits it and opens it again, or says why not [cap:SL-55]', () => {
    const refused = new Map<string, string>()
    let count = 0
    for (const name of readdirSync(folder).filter((n) => /\.ppt$/i.test(n))) {
      const arrived = readOffice(bytesOf(name), name)
      if (isRefusal(arrived)) {
        refused.set(name, arrived.message)
        continue
      }
      count++
      const file = new TryDeck(arrived.snapshot),
        slides = file.deck.slides.length
      expect(checkPackage(OfficePackage.open(asFile(file.deck))), name).toEqual([])
      file.does({
        edit: 'addSlide',
        layout: 'Title Only',
        where: 'end',
        title: 'Added here',
      })
      const again = reopened(file.deck)
      expect(wordsOf(again).at(-1), name).toEqual(['Added here'])
      expect(again.slides.length, name).toBe(slides + 1)
      expect(wordsOf(again).slice(0, slides), name).toEqual(
        wordsOf(openSnapshot(saveSnapshot(file.deck))).slice(0, slides),
      )
    }
    expect(count).toBeGreaterThanOrEqual(113)
    expect([...refused].filter(([name]) => name.startsWith('Password')).map(([, why]) => why)).toEqual(
      Array.from({ length: 3 }, () => saying('has a password')),
    )
    expect([...refused.values()].every((why) => /password|damaged|PowerPoint/.test(why))).toBe(true)
  })
})

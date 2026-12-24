import { deckPages, openSnapshot as openDeck, readDeck, snapshotFor as deckFor, writeDeck } from '@office/deck'
import {
  documentPages,
  openSnapshot as openDocument,
  readDocument,
  snapshotFor as documentFor,
  writeDocument,
} from '@office/doc'
import { loadFonts, type FontBook, type Instruction, type Pages } from '@office/draw'
import { OfficePackage } from '@office/ooxml'
import { readFile } from 'node:fs/promises'
import { beforeAll, describe, expect, it } from 'vitest'
import { chartIn } from './uploaded-chart.ts'

let fonts: FontBook
beforeAll(async () => {
  fonts = await loadFonts((file) => readFile(new URL(`../../../draw/fonts/${file}`, import.meta.url)))
})
const kinds = ['funnel', 'treemap', 'sunburst'] as const
const goods = {
  labels: ['Shoes', 'Hats', 'Phones', 'Laptops'],
  outerLabels: [['Clothes', 'Clothes', 'Tech', 'Tech']],
  series: [{ name: 'Sales', values: [30, 10, 20, 40] }],
}
const wanted = (kind: string): object => ({
  kind,
  title: 'Sold',
  data: kind === 'funnel' ? { labels: goods.labels, series: goods.series } : goods,
})
const flat = (all: readonly Instruction[]): readonly Instruction[] =>
  all.flatMap((i) => ('inside' in i ? [i, ...flat(i.inside)] : [i]))
const wordsOn = (pages: Pick<Pages, 'page'>): string =>
  flat(pages.page(0)?.instructions ?? [])
    .flatMap((i) => (i.kind === 'glyphs' ? [i.text] : []))
    .join(' ')
const notesOn = (pages: Pick<Pages, 'page'>): readonly string[] => pages.page(0)?.notExact ?? []
const holderIn = (bytes: Uint8Array, holder: RegExp): string => {
  const pack = OfficePackage.open(bytes)
  return pack.paths.flatMap((p) => (holder.test(p) ? [pack.text(p) ?? ''] : [])).join('')
}

describe('newer charts on slides and pages', () => {
  it.each(kinds)(
    'H14 draws a %s on a slide, for the editor, a viewer and in a clean copy, without a note [cap:SH-55]',
    (kind) => {
      const { deck } = readDeck(chartIn.deck(wanted(kind)).file()),
        clean = writeDeck(deck, { copy: 'clean' }).bytes
      expect(holderIn(clean, /^ppt\/slides\/[^/]+\.xml$/)).toMatch(/<mc:Choice[^>]* Requires="cx[12]"/)
      for (const seen of [
        deck,
        openDeck(deckFor(deck, 'viewer')),
        openDeck(deckFor(deck, 'commenter')),
        readDeck(clean).deck,
      ]) {
        const pages = deckPages(seen, fonts)
        expect(wordsOn(pages)).toContain('Sold')
        expect(flat(pages.page(0)?.instructions ?? []).filter((i) => i.kind === 'path').length).toBeGreaterThan(3)
        expect(notesOn(pages)).toEqual([])
      }
    },
  )
  it.each(kinds)(
    'H14 draws a %s on a page, for the editor, a viewer and in a clean copy, without a note [cap:SH-55]',
    (kind) => {
      const { doc } = readDocument(chartIn.text(wanted(kind)).file(), 'Charts'),
        clean = writeDocument(doc, { copy: 'clean' }).bytes
      expect(holderIn(clean, /^word\/document\.xml$/)).toMatch(/<mc:Choice[^>]* Requires="cx[12]"/)
      for (const seen of [
        doc,
        openDocument(documentFor(doc, 'viewer')),
        openDocument(documentFor(doc, 'commenter')),
        readDocument(clean, 'Charts').doc,
      ]) {
        const pages = documentPages(seen, fonts)
        expect(wordsOn(pages)).toContain('Sold')
        expect(notesOn(pages)).toEqual([])
      }
    },
  )
  it('P11 keeps a label that was taken off one point away in a clean copy [cap:SH-55]', () => {
    const work = chartIn.deck(wanted('treemap')).altered((pack, chart) => {
      pack.setBytes(
        chart,
        new TextEncoder().encode(
          (pack.text(chart) ?? '').replace('</cx:dataLabels>', '<cx:dataLabelHidden idx="1"/></cx:dataLabels>'),
        ),
      )
    })
    const clean = writeDeck(readDeck(work.file()).deck, { copy: 'clean' }).bytes
    expect(holderIn(clean, /\/charts\/chart[^/]*\.xml$/)).toContain('<cx:dataLabelHidden idx="1"/>')
  })
  it.each(kinds)(
    'A11 gives a %s on a slide words for people who cannot see it, and a jump on click [cap:SH-55]',
    (kind) => {
      const work = chartIn.deck(wanted(kind))
      work.run('setShapeStyle', { shapes: [work.name], look: { description: 'Shoes lead' } })
      work.run('setNavigation', { at: work.name, trigger: 'click', action: { slide: 'Slide 1' } })
      const slide = holderIn(work.again().file(), /^ppt\/slides\/[^/]+\.xml$/)
      expect(slide.match(/descr="Shoes lead"/g)).toHaveLength(2)
      expect(slide.match(/<a:hlinkClick /g)).toHaveLength(2)
      expect(work.says()).toMatchObject({ kind })
    },
  )
  it('H12 gives a funnel an axis, and no series that names it, as Excel does [cap:SH-55]', () => {
    for (const work of [chartIn.deck(wanted('funnel')), chartIn.text(wanted('funnel'))]) {
      const chart = holderIn(work.file(), /\/charts\/chart[^/]*\.xml$/)
      expect(chart).toContain('<cx:axis id="1">')
      expect(chart).not.toContain('<cx:axisId')
    }
  })
})

import { expect, it } from 'vitest'
import { isRefusal } from '@office/core'
import { openSnapshot, readOffice, snapshotFor, writeOffice, type DeckReader } from '@office/deck'
import { bytesOfText, OfficePackage, packFiles, textOfBytes } from '@office/ooxml'
import { asFile, TryDeck } from './try-deck.ts'

const mc = 'http://schemas.openxmlformats.org/markup-compatibility/2006',
  a14 = 'http://schemas.microsoft.com/office/drawing/2010/main',
  m = 'http://schemas.openxmlformats.org/officeDocument/2006/math'
const isSlide = (path: string): boolean => /^ppt\/slides\/[^/]+\.xml$/.test(path),
  isData = (path: string): boolean => path.startsWith('ppt/diagrams/data'),
  isDrawing = (path: string): boolean => path.startsWith('ppt/diagrams/drawing')
function changed(bytes: Uint8Array, change: (path: string, text: string) => string): DeckReader {
  const files = [...OfficePackage.entries(bytes)].map(([path, own]) => ({
    path,
    squeeze: true,
    bytes: /\.(?:xml|rels)$/.test(path) ? bytesOfText(change(path, textOfBytes(own))) : own,
  }))
  const read = readOffice(packFiles(files), 'Extras.pptx')
  if (isRefusal(read)) throw new Error(read.message)
  return openSnapshot(read.snapshot)
}
function copyOf(deck: DeckReader, copy: 'clean' | 'full' = 'clean') {
  const left = writeOffice(deck, { copy, format: 'office', place: undefined })
  if (isRefusal(left)) throw new Error(left.message)
  const files = OfficePackage.entries(left.bytes)
  const text = (of: (path: string) => boolean): string =>
    [...files].flatMap(([path, bytes]) => (of(path) ? [textOfBytes(bytes)] : [])).join('')
  return { notes: left.notes, text }
}
function diagrams(slides: number): Uint8Array {
  const deck = new TryDeck()
  for (let n = 1; n <= slides; n++)
    deck.does(
      { edit: 'addSlide', layout: 'Blank', where: 'end' },
      {
        edit: 'setDiagram',
        action: 'create',
        slide: `Slide ${n}`,
        name: 'Team',
        layout: 'down',
        position: { x: 10, y: 30, width: 640, height: 360 },
        nodes: [
          { id: 1, parent: null, text: 'Board' },
          { id: 2, parent: 1, text: 'West' },
        ],
      },
    )
  return asFile(deck.deck)
}
const undrawn = (path: string, text: string): string =>
  isDrawing(path) ? text.replace(/<dsp:sp[ >][\s\S]*<\/dsp:sp>/, '') : text

it('D08 says before the download that a diagram has no stored picture, also to a viewer [cap:SL-26]', () => {
  const deck = changed(diagrams(1), undrawn),
    said = [
      'A diagram on slide 1 has no stored picture. The text of all its items is in this copy, also of items that PowerPoint may not show',
    ]
  expect(copyOf(deck).notes).toEqual(said)
  expect(copyOf(openSnapshot(snapshotFor(deck, 'viewer'))).notes).toEqual(said)
  expect(copyOf(deck, 'full').notes).toBeUndefined()
  expect(copyOf(changed(diagrams(1), (_, text) => text)).notes).toBeUndefined()
})
it('D08 names many slides with such diagrams in one short note [cap:SL-26]', () => {
  expect(copyOf(changed(diagrams(13), undrawn)).notes).toEqual([
    'Diagrams on slides 1, 2, 3, 4, 5, 6, 7, 8, 9, 10 and 3 more have no stored picture. The text of all their items is in this copy, also of items that PowerPoint may not show',
  ])
})
it('V11 keeps only the items of such a diagram, and no text that is drawn without ink [cap:SL-26] [cap:SL-56]', () => {
  const own = (id: number, type: string, settings: string, said: string): string =>
    `<dgm:pt modelId="${id}" type="${type}"><dgm:prSet phldrT="SECRET prompt"/><dgm:spPr/><dgm:t><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr>${settings}</a:rPr><a:t>${said}</a:t></a:r></a:p></dgm:t></dgm:pt>`
  const extra = [
    own(91, 'asst', '', 'Assistant'),
    own(92, 'node', '<a:noFill/>', 'SECRET ink'),
    own(93, 'parTrans', '', 'SECRET link'),
    own(94, 'sibTrans', '', 'SECRET sibling'),
    own(95, 'pres', '', 'SECRET shape'),
    own(96, 'doc', '', 'SECRET whole'),
  ].join('')
  const deck = changed(diagrams(1), (path, text) =>
      isData(path) ? text.replace('</dgm:ptLst>', `${extra}</dgm:ptLst>`) : undrawn(path, text),
    ),
    words = copyOf(deck).text(isData)
  for (const kept of ['Board', 'West', 'Assistant']) expect(words).toContain(kept)
  expect(words).not.toContain('SECRET')
  expect(copyOf(deck, 'full').text(isData)).toContain('SECRET ink')
})

const run = (said: string, settings = ''): string => `<m:r><a:rPr>${settings}</a:rPr><m:t>${said}</m:t></m:r>`
function withFormula(formula: string, fallbackWords = ' '): DeckReader {
  const deck = new TryDeck()
  deck.does({ edit: 'addSlide', layout: 'Title Only', where: 'end', title: 'Growth' })
  deck.does({
    edit: 'addPicture',
    at: 'Slide 1',
    upload: 'u_logo',
    description: 'Formula',
  })
  return changed(asFile(deck.deck), (path, text) => {
    if (!isSlide(path)) return text
    const image = /r:embed="([^"]+)"/.exec(text)?.[1] ?? ''
    return text.replace(/<p:sp>[\s\S]*?<\/p:sp>/, (shape) => {
      const drawn = shape
        .replace(
          /<p:spPr(?:\/>|>[\s\S]*?<\/p:spPr>)/,
          `<p:spPr><a:blipFill><a:blip r:embed="${image}"/><a:stretch><a:fillRect/></a:stretch></a:blipFill></p:spPr>`,
        )
        .replace('Growth', fallbackWords)
      return `<mc:AlternateContent xmlns:mc="${mc}"><mc:Choice xmlns:a14="${a14}" Requires="a14">${shape.replace('</a:p>', `<a14:m><m:oMath xmlns:m="${m}">${formula}</m:oMath></a14:m></a:p>`)}</mc:Choice><mc:Fallback>${drawn}</mc:Fallback></mc:AlternateContent>`
    })
  })
}
it('F01 keeps the picture beside a formula, and none of the words that only stand beside it [cap:SL-56]', () => {
  const xml = copyOf(withFormula(run('x+1'), 'SECRET')).text(isSlide)
  expect(/<mc:Fallback>[\s\S]*<\/mc:Fallback>/.exec(xml)?.[0]).toMatch(/<a:blip r:embed="[^"]+"/)
  expect(xml).toContain('<m:t>x+1</m:t>')
  expect(xml).not.toContain('SECRET')
})
it('F01 leaves out what a formula draws without ink [cap:SL-56]', () => {
  const xml = copyOf(withFormula(run('x+1') + run('SECRET', '<a:noFill/>'))).text(isSlide)
  expect(xml).toContain('<m:t>x+1</m:t>')
  expect(xml).not.toContain('SECRET')
})
it('F01 leaves no empty formula behind [cap:SL-56]', () => {
  const xml = copyOf(withFormula('<m:unknown/>')).text(isSlide)
  expect(xml).toContain('Growth')
  expect(xml).not.toMatch(/a14:m\b|m:oMath/)
})

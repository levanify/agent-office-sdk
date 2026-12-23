import { expect, it } from 'vitest'
import { isRefusal } from '@office/core'
import { openSnapshot, readOffice, snapshotFor, writeOffice, type DeckReader } from '@office/deck'
import { bytesOfText, OfficePackage, packFiles, textOfBytes } from '@office/ooxml'
import { asFile, TryDeck } from './try-deck.ts'

const labels = ['Board', 'West', 'Shared services']
function fileWithDiagram(): Uint8Array {
  const deck = new TryDeck()
  deck.does({ edit: 'addSlide', layout: 'Blank', where: 'end' })
  deck.does({
    edit: 'setDiagram',
    action: 'create',
    slide: 'Slide 1',
    name: 'Team',
    layout: 'down',
    position: { x: 10, y: 30, width: 640, height: 360 },
    nodes: labels.map((text, i) => ({ id: i + 1, parent: i === 0 ? null : 1, text })),
  })
  return asFile(deck.deck)
}
function changed(change: (path: string, text: string) => string | undefined): DeckReader {
  const files = [...OfficePackage.entries(fileWithDiagram())].flatMap(([path, bytes]) => {
    if (!/\.(?:xml|rels)$/.test(path)) return [{ path, bytes, squeeze: true }]
    const text = change(path, textOfBytes(bytes))
    return text === undefined ? [] : [{ path, bytes: bytesOfText(text), squeeze: true }]
  })
  const read = readOffice(packFiles(files), 'Team.pptx')
  if (isRefusal(read)) throw new Error(read.message)
  return openSnapshot(read.snapshot)
}
const isDrawing = (path: string): boolean => /^ppt\/diagrams\/drawing[^/]*\.xml$/.test(path)
const emptied = (path: string, text: string): string =>
  isDrawing(path) ? text.replace(/<dsp:sp[ >][\s\S]*<\/dsp:sp>/, '') : text
const removed = (path: string, text: string): string | undefined =>
  isDrawing(path)
    ? undefined
    : text
        .replace(/<Relationship [^>]*\/diagramDrawing"[^>]*\/>/g, '')
        .replace(/<Override [^>]*\/ppt\/diagrams\/drawing[^>]*\/>/g, '')
function wordsInCleanCopy(deck: DeckReader): readonly string[] {
  const left = writeOffice(deck, { copy: 'clean', format: 'office', place: undefined })
  if (isRefusal(left)) throw new Error(left.message)
  return [...OfficePackage.entries(left.bytes)]
    .filter(([path]) => path.startsWith('ppt/diagrams/data'))
    .flatMap(([, bytes]) => [...textOfBytes(bytes).matchAll(/<a:t>([^<]*)<\/a:t>/g)].map(([, word]) => word ?? ''))
}

it.each([
  ['an empty stored drawing', emptied],
  ['no stored drawing', removed],
])('D08 F01 keeps the words of a diagram with %s in the clean copy [cap:SL-26] [cap:SL-56]', (_, change) => {
  const deck = changed(change)
  expect(wordsInCleanCopy(deck).toSorted()).toEqual(labels.toSorted())
  expect(wordsInCleanCopy(openSnapshot(snapshotFor(deck, 'viewer'))).toSorted()).toEqual(labels.toSorted())
})
it('V11 still leaves out words that the stored drawing of a diagram does not show [cap:SL-26] [cap:SL-56]', () => {
  const deck = changed((path, text) => (isDrawing(path) ? text.replaceAll('West', '') : text))
  expect(wordsInCleanCopy(deck).toSorted()).toEqual(['Board', 'Shared services'])
})

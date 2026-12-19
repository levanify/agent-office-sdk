import { describe, expect, it } from 'vitest'
import { changed, copy, guarded, notesOf, openSnapshot, readDeck, saveSnapshot, shapesOn, type DeckReader } from '@office/deck'
import { ArtifactId, type Recorded } from '@office/core'
import { checkPackage, OfficePackage, textOfBytes, unpackFiles } from '@office/ooxml'
import { asFile, changedFile, filled, reopened, TryDeck } from './try-deck.ts'

const marker = 'Takeover price 48'
function marked(book: Uint8Array): Uint8Array {
  return changedFile(book, (path, text) => (path === 'xl/worksheets/sheet1.xml' ? text.replace('</row>', `<c r="Z1" t="inlineStr"><is><t>${marker}</t></is></c></row>`) : text))
}
const hiding = (xml: string): string => xml.split('<p:sp>').map((shape) => (shape.includes('Not for the client') ? shape.replace('<p:cNvPr ', '<p:cNvPr hidden="1" ') : shape)).join('<p:sp>')
function source(): DeckReader {
  const file = filled('z')
  file.does({ edit: 'addShape', slide: 'Slide 3', kind: 'rect', position: { x: 10, y: 10, width: 90, height: 40 }, text: 'Not for the client' }, { edit: 'setNotes', slide: 'Slide 3', text: 'Say nothing of the price' })
  const bytes = new Map(unpackFiles(changedFile(asFile(file.deck), (path, text) => (path.startsWith('ppt/slides/slide') ? hiding(text) : text))))
  for (const [path, part] of bytes) if (path.endsWith('.xlsx')) bytes.set(path, marked(part))
  return readDeck(new OfficePackage(bytes).save()).deck
}
const addressesOf = (deck: DeckReader, slide: number): readonly string[] => { const entry = deck.slides[slide - 1]; return entry === undefined ? [] : shapesOn(deck.tree(entry.path)).map((s) => `Slide ${slide}/${s.name}`) }
const faultsIn = (bytes: Uint8Array): readonly string[] => checkPackage(OfficePackage.open(bytes)).map((f) => JSON.stringify(f))
const from = { artifact: 'a_other', revision: 1 } as const
function holds(deck: DeckReader, text: string): boolean {
  const within = (bytes: Uint8Array): boolean => [...unpackFiles(bytes)].some(([path, part]) => (path.endsWith('.xlsx') ? within(part) : textOfBytes(part).includes(text)))
  return within(saveSnapshot(deck)) || within(asFile(deck))
}
const said = (file: TryDeck, recorded: Recorded): readonly string[] => changed(file.deck, recorded, { read: new Set(), most: 20 }).notes
const opened = (shared: readonly string[]): TryDeck => new TryDeck(undefined, { others: new Map([['a_other', source()]]), shared: new Set(shared) })
const secrets = [marker, 'Not for the client', 'Say nothing of the price'] as const

describe('what goes along when a slide goes to another deck', () => {
  it('P12 D06 leaves notes, hidden shapes and the workbook where not everybody may see them, and says so', () => {
    const file = opened([]), done = file.does({ edit: 'duplicateSlide', slide: 'Slide 3', from })
    expect(secrets.filter((s) => holds(file.deck, s))).toEqual([])
    expect(said(file, done)).toEqual(['Copied without the speaker notes, the workbook behind a chart and what is hidden, because some people who may edit this file may not edit the file where that was first written'])
    expect(faultsIn(asFile(file.deck))).toEqual([])
    file.does({ edit: 'setChartData', chart: addressesOf(file.deck, 1).find((a) => a.includes('Chart')) ?? '', data: { labels: ['2024', '2025'], series: [{ name: 'Services', values: [7, 8] }] } })
    expect(faultsIn(asFile(file.deck))).toEqual([])
  })
  it('P12 D06 takes everything along where everybody may edit the other deck, and says nothing', () => {
    const file = opened(['a_other']), done = file.does({ edit: 'duplicateSlide', slide: 'Slide 3', from })
    expect([secrets.filter((s) => !holds(file.deck, s)), said(file, done), notesOf(reopened(file.deck), reopened(file.deck).slides[0]?.path ?? '')]).toEqual([[], [], 'Say nothing of the price'])
    expect(faultsIn(asFile(file.deck))).toEqual([])
  })
  it('P12 remembers where notes and workbooks were first written, through copies of copies and copied charts', () => {
    const file = opened(['a_other'])
    file.does({ edit: 'duplicateSlide', slide: 'Slide 3', from })
    const chart = addressesOf(file.deck, 1).find((a) => a.includes('Chart')) ?? ''
    file.does({ edit: 'copyChart', chart, to: 'Slide 1' }, { edit: 'duplicateSlide', slide: 'Slide 1' })
    const origins = (deck: DeckReader): readonly string[] => guarded(deck).map((g) => `${g.what} ${g.from ?? 'here'}`)
    expect(new Set(origins(file.deck))).toEqual(new Set(['speaker note a_other', 'workbook a_other']))
    const again = openSnapshot(copy(file.deck, { role: 'owner', from: ArtifactId.parse('a_second') }))
    expect(new Set(origins(again))).toEqual(new Set(['speaker note a_other', 'workbook a_other']))
    const third = new TryDeck(undefined, { others: new Map([['a_second', again]]), shared: new Set(['a_second']) }), done = third.does({ edit: 'duplicateSlide', slide: 'Slide 1', from: { artifact: 'a_second', revision: 1 } })
    expect([secrets.filter((s) => holds(third.deck, s)), said(third, done).length]).toEqual([[], 1])
  })
  it('P12 D06 copies single shapes by the same rule', () => {
    const other = source(), all = addressesOf(other, 3), chart = all.find((a) => a.includes('Chart')) ?? '', hidden = all.at(-1) ?? ''
    const file = new TryDeck(undefined, { others: new Map([['a_other', other]]) })
    file.does({ edit: 'addSlide', layout: 'Title Only', title: 'Here' })
    const done = file.does({ edit: 'copyShapes', shapes: [chart], to: 'Slide 1', from })
    expect([holds(file.deck, marker), said(file, done)]).toEqual([false, ['Copied without the workbook behind a chart, because some people who may edit this file may not edit the file where that was first written']])
    expect(file.tries({ edit: 'copyShapes', shapes: [hidden], to: 'Slide 1', from })).toMatchObject({ refused: 'unsupported' })
    expect(shapesOn(file.deck.tree(file.deck.slides[0]?.path ?? '')).filter((s) => s.kind === 'chart')).toHaveLength(1)
  })
})

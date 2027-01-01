import { Schema } from 'effect'
import { Address, Amount, ArtifactId, isRefusal, OpenArtifact, type LinkedRange, type RawEdit } from '@office/core'
import { deck, emptyDeck, layoutsOf, saveSnapshot, type Deck, type DeckReader } from '@office/deck'

const linked = (artifact: string, address: string): LinkedRange => ({
  artifact: Schema.decodeUnknownSync(ArtifactId)(artifact),
  address: Schema.decodeUnknownSync(Address)(address),
  revision: 4,
  mark: 'm1',
  format: '#,##0.0',
  rows: [[{ kind: 'number', number: Schema.decodeUnknownSync(Amount)(48.2) }]],
  shown: [['48.2']],
  old: false,
})
const context = () => {
  let count = 0
  return {
    ids: { next: () => `m${(++count).toString(36).padStart(8, '0')}` },
    author: 'u_me',
    authorName: 'Ada',
    now: '2026-12-19T00:00:00.000Z',
    linked,
    upload: () => undefined,
  }
}
type Say = (edits: readonly RawEdit[]) => DeckReader
function made(go: (say: Say, deck: DeckReader) => void): Uint8Array {
  const open = new OpenArtifact<DeckReader, Deck>(deck, saveSnapshot(emptyDeck('Plan'))),
    all = context()
  const say: Say = (edits) => {
    const done = open.request(edits, all, { now: all.now, fresh: 'no' })
    if ('refusal' in done) throw new Error(isRefusal(done.refusal) ? done.refusal.message : 'Refused')
    return open.reader
  }
  go(say, open.reader)
  return open.save()
}
const layoutNamed = (reader: DeckReader, type: string): string =>
  layoutsOf(reader).find((l) => l.type === type)?.name ?? layoutsOf(reader)[0]?.name ?? ''
const last = (reader: DeckReader): string => `Slide ${reader.slides.length}`
export const smallDeck = (): Uint8Array =>
  made((say, start) => {
    const titled = layoutNamed(start, 'obj'),
      plain = layoutNamed(start, 'blank'),
      first = say([{ edit: 'addSlide', layout: titled, where: 'end' }]),
      one = last(first)
    say([{ edit: 'setText', at: `${one}/Title 1`, text: 'Three shapes and a title' }])
    say([
      {
        edit: 'addShape',
        slide: one,
        kind: 'rect',
        position: { x: 100, y: 200, width: 120, height: 80 },
        text: 'Plum',
        name: 'Plum',
      },
      {
        edit: 'addShape',
        slide: one,
        kind: 'ellipse',
        position: { x: 300, y: 220, width: 120, height: 80 },
        text: 'Pear',
        name: 'Pear',
      },
      {
        edit: 'addShape',
        slide: one,
        kind: 'roundRect',
        position: { x: 520, y: 210, width: 140, height: 90, rotation: 30 },
        text: 'Turned',
        name: 'Turned',
      },
      {
        edit: 'addShape',
        slide: one,
        kind: 'text',
        position: { x: 100, y: 340, width: 300, height: 40 },
        text: 'A text box with a few words in it',
        name: 'Words',
      },
    ])
    const two = last(say([{ edit: 'addSlide', layout: plain, where: 'end' }]))
    say([
      {
        edit: 'addTable',
        slide: two,
        position: { x: 80, y: 60, width: 480, height: 120 },
        rows: 3,
        columns: 4,
        content: [
          ['Fruit', '2024', '2025', '2026'],
          ['Plums', '10', '12', '15'],
          ['Pears', '7', '8', '9'],
        ],
      },
      {
        edit: 'addChart',
        on: two,
        kind: 'column',
        data: {
          labels: ['2024', '2025', '2026'],
          series: [
            { name: 'Plums', values: [10, 12, 15] },
            { name: 'Pears', values: [7, 8, 9] },
          ],
        },
        title: 'Fruit',
        position: { x: 80, y: 240, width: 480, height: 250 },
      },
    ])
    say([{ edit: 'addSlide', layout: titled, where: 'end' }])
  })
export const longDeck = (slides: number): Uint8Array =>
  made((say, start) => {
    const titled = layoutNamed(start, 'obj')
    for (let i = 1; i <= slides; i++) {
      const at = last(say([{ edit: 'addSlide', layout: titled, where: 'end' }]))
      say([
        { edit: 'setText', at: `${at}/Title 1`, text: `Part ${i}` },
        ...Array.from({ length: 12 }, (_, k): RawEdit => ({
          edit: 'addShape',
          slide: at,
          kind: k % 2 === 0 ? 'rect' : 'ellipse',
          position: { x: 60 + (k % 6) * 140, y: 180 + Math.floor(k / 6) * 130, width: 110, height: 90 },
          text: `Box ${i}.${k + 1}`,
        })),
      ])
    }
  })
export const linkedDeck = (): Uint8Array =>
  made((say, start) => {
    const one = last(say([{ edit: 'addSlide', layout: layoutNamed(start, 'blank'), where: 'end' }]))
    say([
      {
        edit: 'addShape',
        slide: one,
        kind: 'text',
        position: { x: 100, y: 200, width: 400, height: 40 },
        name: 'Debt',
        text: [{ text: 'Net debt is ' }, { linked: { artifact: 'a_1', address: 'Model!C12' } }, { text: ' million' }],
      },
    ])
  })

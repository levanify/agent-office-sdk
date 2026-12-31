import { Schema } from 'effect'
import { expect } from 'vitest'
import {
  Address,
  Amount,
  ArtifactId,
  isRefusal,
  OpenArtifact,
  type ArtifactType,
  type CameBack,
  type Context,
} from '@office/core'
import { emptyDeck } from '../file/empty-deck.ts'
import { saveSnapshot } from '../file/snapshot.ts'
import { writeDeck } from '../file/write-deck.ts'
import type { Deck, DeckReader } from '../model/deck.ts'
import { fromBase64 } from '../model/encoding.ts'
import { shapesOn } from '../model/shapes.ts'
import { shownAt } from '../read/places.ts'
import { cameBack } from './came-back.ts'

const pictures: Readonly<Record<string, string>> = {
  u_logo: 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==',
  u_other: 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==',
}
export const pictureBytes = (id: string): Uint8Array => fromBase64(pictures[id] ?? '')
export interface AskedEdit {
  readonly edit: string
  readonly [field: string]: unknown
}
export type DeckType = ArtifactType<string, DeckReader, Deck>
export class LiveDeck {
  readonly #file: OpenArtifact<DeckReader, Deck>
  readonly #names: string
  #made = 0
  constructor(deckType: DeckType, snapshot: Uint8Array, names: string) {
    this.#file = new OpenArtifact(deckType, snapshot)
    this.#names = names
  }
  get deck(): DeckReader {
    return this.#file.reader
  }
  readonly save = (): Uint8Array => this.#file.save()
  readonly #context = (): Context => ({
    ids: { next: () => `${this.#names}${++this.#made}n` },
    author: 'u_1',
    authorName: 'Ann',
    now: '2026-12-19T09:00:00.000Z',
    upload: (id) => (id in pictures ? pictureBytes(id) : undefined),
    linked: (id, address) => ({
      artifact: Schema.decodeUnknownSync(ArtifactId)(id),
      address: Schema.decodeUnknownSync(Address)(address),
      rows: [[{ kind: 'number', number: Schema.decodeUnknownSync(Amount)(48.2) }]],
      shown: [['48.2']],
      format: undefined,
      revision: 3,
      mark: 'q/r_1/c_1|one',
      old: false,
      labels: [],
    }),
  })
  readonly does = (...edits: readonly AskedEdit[]): this => {
    const done = this.#file.request(edits, this.#context(), { now: '2026-12-19T09:00:00', fresh: 'no' })
    if ('refusal' in done)
      throw new Error(`${edits.map((e) => e.edit).join(', ')} was refused. ${done.refusal.message}`)
    return this
  }
  readonly accept = (said: CameBack): this => {
    const done =
      said.edits.length === 0
        ? undefined
        : this.#file.accept(said.edits, { now: '2026-12-19T10:00:00', fresh: 'no' }, {}, 'undo')
    if (isRefusal(done)) throw new Error(`The edits were refused. ${done.message}`)
    return this
  }
  readonly words = (): readonly string[] =>
    this.deck.slides.map((s) =>
      shapesOn(this.deck.tree(s.path))
        .map((x) => x.name)
        .join(' | '),
    )
}
export interface Upload {
  readonly mine: Uint8Array
  readonly gave: Uint8Array
  readonly copy: 'full' | 'clean'
}
export const givenFrom = (live: LiveDeck, copy: 'full' | 'clean' = 'full'): Upload => ({
  mine: live.save(),
  gave: writeDeck(live.deck, { copy }).bytes,
  copy,
})
export function comparedWith({ mine, gave }: Upload, came: Uint8Array, names = 'up'): CameBack {
  let made = 0
  const said = cameBack({
    mine,
    gave,
    came,
    name: 'Tried.pptx',
    now: '2026-12-19T10:00:00.000Z',
    ids: { next: () => `${names}${++made}n` },
  })
  if (isRefusal(said)) throw new Error(said.message)
  return said
}
export interface Taken {
  readonly said: CameBack
  readonly after: LiveDeck
  readonly kinds: readonly string[]
  readonly asked: readonly string[]
  readonly twins: readonly string[]
}
export interface Uploads {
  readonly opened: (snapshot?: Uint8Array, names?: string) => LiveDeck
  readonly liveDeck: () => LiveDeck
  readonly madeDeck: () => Upload
  readonly takenOver: (upload: Upload, came: Uint8Array, settles?: boolean) => Taken
}
export function uploadsOf(deckType: DeckType): Uploads {
  const opened = (snapshot: Uint8Array = saveSnapshot(emptyDeck('Tried')), names = 't'): LiveDeck =>
    new LiveDeck(deckType, snapshot, names)
  const replayed = (mine: Uint8Array, said: CameBack): LiveDeck => opened(opened(mine).accept(said).save(), 'z')
  function takenOver(upload: Upload, came: Uint8Array, settles = true): Taken {
    const said = comparedWith(upload, came),
      after = replayed(upload.mine, said),
      again = comparedWith(upload, came),
      before = opened(upload.mine).deck
    expect(again).toEqual(said)
    expect(replayed(upload.mine, again).save()).toEqual(after.save())
    if (settles) expect(comparedWith(givenFrom(after, upload.copy), came, 'again').edits.map((e) => e.edit)).toEqual([])
    return {
      said,
      after,
      kinds: said.edits.map((e) => e.edit),
      asked: said.asks.map((a) => a.shownAt),
      twins: said.twins.map((place) => shownAt(before, place) ?? 'gone'),
    }
  }
  function liveDeck(): LiveDeck {
    return opened()
      .does({
        edit: 'addSlide',
        layout: 'Title and Content',
        title: 'Revenue grew 12%',
        texts: ['First point\nSecond point'],
        notes: 'Say this slowly',
      })
      .does(
        { edit: 'addSlide', layout: 'Title Only', title: 'What we own' },
        { edit: 'addSlide', layout: 'Title Only', title: 'What comes next' },
      )
      .does(
        {
          edit: 'addTable',
          slide: 'Slide 2',
          position: { x: 60, y: 140, width: 600 },
          content: [
            ['Year', 'Revenue', 'Cost'],
            ['2026', '120', '80'],
            ['2027', '140', '90'],
          ],
        },
        { edit: 'addPicture', at: 'Slide 2', upload: 'u_logo', description: 'Logo' },
      )
      .does(
        {
          edit: 'addShape',
          slide: 'Slide 3',
          kind: 'ellipse',
          position: { x: 60, y: 300, width: 100, height: 60 },
          text: 'Round',
        },
        {
          edit: 'addShape',
          slide: 'Slide 3',
          kind: 'rect',
          position: { x: 260, y: 300, width: 100, height: 60 },
          text: 'Square',
        },
      )
      .does(
        {
          edit: 'addShape',
          slide: 'Slide 3',
          kind: 'text',
          position: { x: 60, y: 200, width: 300, height: 40 },
          text: 'A note of 60',
        },
        {
          edit: 'addChart',
          on: 'Slide 3',
          kind: 'column',
          title: 'Growth',
          data: { labels: ['2024', '2025', '2026'], series: [{ name: 'Services', values: [100, 112, 125] }] },
        },
      )
  }
  const madeDeck = (): Upload => givenFrom(liveDeck())
  return { opened, liveDeck, madeDeck, takenOver }
}

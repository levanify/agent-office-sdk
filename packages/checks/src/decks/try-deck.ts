import { Schema } from 'effect'
import {
  Address,
  Amount,
  ArtifactId,
  isRefusal,
  OpenArtifact,
  type Context,
  type Recorded,
  type Refusal,
} from '@office/core'
import { OfficePackage, bytesOfText, textOfBytes, unpackFiles } from '@office/ooxml'
import {
  deck as deckType,
  emptyDeck,
  readDeck,
  saveSnapshot,
  shapesOn,
  writeDeck,
  type Deck,
  type DeckReader,
  type ShapeView,
} from '@office/deck'
import { filesToEmbed } from './files-to-embed.ts'

export const picture = new Uint8Array(
  Buffer.from(
    'iVBORw0KGgoAAAANSUhEUgAAAAQAAAACCAIAAADwyuo0AAAAEUlEQVR42mP4z8AARwzIHAA30QP93lYYrgAAAABJRU5ErkJggg==',
    'base64',
  ),
)
export interface Asked {
  readonly edit: string
  readonly [field: string]: unknown
}
export type LinkedNumber = {
  readonly number: number
  readonly shown: string
  readonly mark: string
  readonly format?: string
}

export class TryDeck {
  readonly #file: OpenArtifact<DeckReader, Deck>
  readonly #linked: LinkedNumber | undefined
  readonly #others: ReadonlyMap<string, DeckReader>
  readonly #shared: ReadonlySet<string>
  readonly #names: string
  readonly #cut: Context['cut']
  #made = 0
  constructor(
    snapshot: Uint8Array = saveSnapshot(emptyDeck('Tried')),
    {
      linked,
      others = new Map(),
      shared = new Set(),
      names = 't',
      cut,
    }: {
      readonly cut?: Context['cut']
      readonly shared?: ReadonlySet<string>
      readonly names?: string
      readonly linked?: LinkedNumber
      readonly others?: ReadonlyMap<string, DeckReader>
    } = {},
  ) {
    this.#file = new OpenArtifact(deckType, snapshot)
    this.#linked = linked
    this.#others = others
    this.#names = names
    this.#cut = cut
    this.#shared = shared
  }
  get deck(): DeckReader {
    return this.#file.reader
  }
  get shared(): OpenArtifact<DeckReader, Deck> {
    return this.#file
  }
  readonly context = (): Context => ({
    ids: { next: () => `${this.#names}${++this.#made}n` },
    cut: this.#cut,
    author: 'u_1',
    authorName: 'Ann',
    now: '2026-12-19T09:00:00.000Z',
    upload: (id) =>
      filesToEmbed.get(id) ??
      (id === 'u_gone'
        ? undefined
        : id === 'u_audio'
          ? syntheticWave()
          : id === 'u_video'
            ? syntheticMovie()
            : id === 'u_truncated'
              ? syntheticMovie().subarray(0, -1)
              : id === 'u_external'
                ? externalMovie()
                : id === 'u_poster'
                  ? moviePoster
                  : picture),
    linked: (id, address) =>
      this.#linked === undefined
        ? undefined
        : {
            artifact: Schema.decodeUnknownSync(ArtifactId)(id),
            address: Schema.decodeUnknownSync(Address)(address),
            rows: [[{ kind: 'number', number: Schema.decodeUnknownSync(Amount)(this.#linked.number) }]],
            shown: [[this.#linked.shown]],
            format: this.#linked.format,
            revision: 2,
            mark: this.#linked.mark,
            old: false,
          },
    source: (id) => {
      const file = this.#others.get(id)
      return file === undefined ? undefined : { file, allMayEdit: (from) => this.#shared.has(from) }
    },
  })
  save(): Uint8Array {
    return this.#file.save()
  }
  tries(...edits: readonly Asked[]): Recorded | Refusal {
    const done = this.#file.request(edits, this.context(), { now: '2026-12-19T09:00:00', fresh: 'no' })
    return 'refusal' in done ? done.refusal : done
  }
  does(...edits: readonly Asked[]): Recorded {
    const done = this.tries(...edits)
    if (isRefusal(done)) throw new Error(`${edits.map((e) => e.edit).join(', ')} was refused. ${done.message}`)
    return done
  }
  shapes(slide: number): readonly ShapeView[] {
    const entry = this.deck.slides[slide - 1]
    return entry === undefined ? [] : shapesOn(this.deck.tree(entry.path))
  }
  names(slide: number): readonly string[] {
    return this.shapes(slide).map((s) => s.name)
  }
}
export function filled(names = 'f'): TryDeck {
  const file = new TryDeck(undefined, { names, linked: { number: 48.2, shown: '48.2', mark: 'q/r_1/c_1|one' } })
  file.does({
    edit: 'addSlide',
    layout: 'Title and Content',
    where: 'end',
    title: 'Revenue grew 12%',
    texts: ['First point\nSecond point'],
    notes: 'Say this slowly',
  })
  file.does(
    { edit: 'addSlide', layout: 'Title Only', where: 'end', title: 'What we own' },
    { edit: 'addSlide', layout: 'Title Only', where: 'end', title: 'Next' },
  )
  file.does(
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
  file.does(
    {
      edit: 'addShape',
      slide: 'Slide 3',
      kind: 'ellipse',
      position: { x: 60, y: 300, width: 100, height: 60 },
      text: 'Round',
    },
    { edit: 'addShape', slide: 'Slide 3', kind: 'rect', position: { x: 260, y: 300, width: 100, height: 60 } },
    {
      edit: 'addShape',
      slide: 'Slide 3',
      kind: 'text',
      position: { x: 60, y: 100, width: 200, height: 40 },
      text: 'A note of 60',
    },
  )
  file.does(
    { edit: 'groupShapes', shapes: ['Slide 3/Oval 2', 'Slide 3/Rectangle 3'], group: true },
    {
      edit: 'addChart',
      on: 'Slide 3',
      kind: 'column',
      title: 'Growth',
      data: {
        labels: ['2024', '2025', '2026'],
        series: [
          { name: 'Services', values: [100, 112, 131] },
          { name: 'Devices', values: [40, 41, 39] },
        ],
      },
    },
  )
  file.does(
    { edit: 'addComment', at: 'Slide 1/Title 1', text: 'Really?' },
    { edit: 'citeSource', at: 'Slide 2/Table 2', web: 'https://example.com/report', quote: '120' },
  )
  return file
}

export function changedFile(
  bytes: Uint8Array,
  change: (path: string, text: string) => string,
  added: ReadonlyMap<string, string> = new Map(),
): Uint8Array {
  const before = OfficePackage.open(bytes),
    files = new Map<string, Uint8Array>()
  for (const path of before.paths) {
    const part = before.bytes(path) ?? new Uint8Array(),
      isText = /\.(xml|rels)$/.test(path)
    files.set(path, isText ? bytesOfText(change(path, textOfBytes(part))) : part)
  }
  for (const [path, text] of added) files.set(path, bytesOfText(text))
  return new OfficePackage(files).save()
}
export const asFile = (deck: DeckReader): Uint8Array => writeDeck(deck).bytes
export const reopened = (deck: DeckReader): Deck => readDeck(asFile(deck), 'again').deck
export function partsWith(bytes: Uint8Array, text: string): readonly string[] {
  return [...unpackFiles(bytes)].filter(([, part]) => textOfBytes(part).includes(text)).map(([path]) => path)
}
export const onItsSlides = (deck: DeckReader): unknown => deck.slides.map((s) => [s, deck.tree(s.path)])
export function onSavedSlides(deck: DeckReader): unknown {
  const saved = reopened(deck)
  return [deck.slides, saved.slides.map((s) => [s.id, saved.tree(s.path)])]
}
export function marginOf(deck: DeckReader): unknown {
  const { links, sources, comments } = deck.margin,
    sorted = (all: readonly unknown[]): readonly string[] => all.map((x) => JSON.stringify(x)).sort()
  return [links, sources, comments].map(sorted)
}
export const idsAndNames = (deck: DeckReader): string =>
  JSON.stringify(deck.slides.map((s) => [s.id, shapesOn(deck.tree(s.path)).map((x) => [x.id, x.name])]))

export function syntheticWave(): Uint8Array {
  const bytes = new Uint8Array(16044),
    view = new DataView(bytes.buffer)
  bytes.set(bytesOfText('RIFF'))
  bytes.set(bytesOfText('WAVEfmt '), 8)
  bytes.set(bytesOfText('data'), 36)
  view.setUint32(4, 16036, true)
  view.setUint32(16, 16, true)
  view.setUint16(20, 1, true)
  view.setUint16(22, 1, true)
  view.setUint32(24, 8000, true)
  view.setUint32(28, 8000, true)
  view.setUint16(32, 1, true)
  view.setUint16(34, 8, true)
  view.setUint32(40, 16000, true)
  for (let i = 44; i < bytes.length; i++) bytes[i] = i % 20 < 10 ? 132 : 124
  return bytes
}

export function syntheticMovie(): Uint8Array {
  return new Uint8Array(
    Buffer.from(
      'AAAAIGZ0eXBpc29tAAACAGlzb21pc28yYXZjMW1wNDEAAANMbW9vdgAAAGxtdmhkAAAAAAAAAAAAAAAAAAAD6AAAB9AAAQAAAQAAAAAAAAAAAAAAAAEAAAAAAAAAAAAAAAAAAAABAAAAAAAAAAAAAAAAAABAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAgAAApt0cmFrAAAAXHRraGQAAAADAAAAAAAAAAAAAAABAAAAAAAAB9AAAAAAAAAAAAAAAAAAAAAAAAEAAAAAAAAAAAAAAAAAAAABAAAAAAAAAAAAAAAAAABAAAAAAGAAAAA2AAAAAAAkZWR0cwAAABxlbHN0AAAAAAAAAAEAAAfQAAAAAAABAAAAAAITbWRpYQAAACBtZGhkAAAAAAAAAAAAAAAAAABAAAAAgABVxAAAAAAALWhkbHIAAAAAAAAAAHZpZGUAAAAAAAAAAAAAAABWaWRlb0hhbmRsZXIAAAABvm1pbmYAAAAUdm1oZAAAAAEAAAAAAAAAAAAAACRkaW5mAAAAHGRyZWYAAAAAAAAAAQAAAAx1cmwgAAAAAQAAAX5zdGJsAAAAunN0c2QAAAAAAAAAAQAAAKphdmMxAAAAAAAAAAEAAAAAAAAAAAAAAAAAAAAAAGAANgBIAAAASAAAAAAAAAABDExhdmMgbGlieDI2NAAAAAAAAAAAAAAAAAAAAAAAAAAAGP//AAAAMGF2Y0MBQsAK/+EAGGdCwArZBifmwEQAAAMABAAAAwBAPEiZIAEABWjLg8sgAAAAEHBhc3AAAAABAAAAAQAAABRidHJ0AAAAAAAABIgAAAAAAAAAGHN0dHMAAAAAAAAAAQAAABAAAAgAAAAAIHN0c3MAAAAAAAAABAAAAAEAAAAFAAAACQAAAA0AAAAcc3RzYwAAAAAAAAABAAAAAQAAABAAAAABAAAAVHN0c3oAAAAAAAAAAAAAABAAAAAqAAAACgAAAAsAAAAKAAAAKgAAAAoAAAAKAAAACgAAACoAAAAKAAAACwAAAAoAAAAqAAAACgAAAAoAAAAKAAAAFHN0Y28AAAAAAAAAAQAAA3wAAAA9dWR0YQAAADVtZXRhAAAAAAAAACFoZGxyAAAAAAAAAABtZGlyYXBwbAAAAAAAAAAAAAAAAAhpbHN0AAAACGZyZWUAAAEqbWRhdAAAACZliIQEPEYoAAoSxwABH1jgACwhJycnJyddddddddddddddddddeAAAAAZBmjgIeGYAAAAHQZpUAh4ZgAAAAAZBmmAQ8MwAAAAmZYiCAS8RigACovHAAEo2OAAL60nJycnJ1111111111111111114AAAAGQZo4H+GYAAAABkGaVAf4ZgAAAAZBmmA7wzAAAAAmZYiEBLxGKAAMxMcAAX1o4AAiQycnJycnXXXXXXXXXXXXXXXXXXgAAAAGQZo4CHhmAAAAB0GaVAIeGYAAAAAGQZpgEPDMAAAAJmWIggEvEYoAAzExwABfWjgACJDJycnJyddddddddddddddddddeAAAABkGaOB/hmAAAAAZBmlQH+GYAAAAGQZpgO8Mw',
      'base64',
    ),
  )
}
function externalMovie(): Uint8Array {
  const bytes = syntheticMovie()
  const at = Buffer.from(bytes).indexOf('url ')
  if (at < 0) throw new Error('Missing video data reference')
  bytes[at + 7] = 0
  return bytes
}

export const moviePoster = new Uint8Array(
  Buffer.from(
    'iVBORw0KGgoAAAANSUhEUgAAAGAAAAA2CAIAAAC3LQuFAAAAa0lEQVR4nO3QMQ0AIAwAsHnZMwEzgn8pcCCDJTSpgsauHiXXGUWQIEGCBAkSJEiQIEGCBAkSJEiQIEGCBAkSJEiQIEGCBAkS9DRIkCBBggQJEiRIkCBBggQJEiRIkCBBggQJEiRIkCBBPwRdovsghcygqM0AAAAASUVORK5CYII=',
    'base64',
  ),
)

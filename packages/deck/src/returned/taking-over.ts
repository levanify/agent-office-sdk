import { Schema } from 'effect'
import {
  UserText,
  isRefusal,
  placeFrom,
  type Asked,
  type AnyStep,
  type CameBack,
  type Context,
  type ListedEdit,
  type Place,
  type StoredEdit,
} from '@office/core'
import { putMarginBack, type MarginReader } from '@office/draw'
import type { DeckChange } from '../model/changes.ts'
import type { Deck, DeckReader } from '../model/deck.ts'
import { putBack } from '../edits/undo/put-back.ts'
import { shownAt } from '../read/places.ts'
const readUserText = Schema.decodeUnknownSync(UserText)

export type Ordinary =
  | 'rename'
  | 'setText'
  | 'setPosition'
  | 'setShapeStyle'
  | 'setTableCells'
  | 'setTableLayout'
  | 'setNotes'
  | 'setSlide'
  | 'setBackground'
  | 'replacePicture'
  | 'addSlide'
  | 'deleteSlides'
  | 'moveSlides'
  | 'addShape'
  | 'deleteShapes'
  | 'arrangeShapes'
  | 'groupShapes'
  | 'linkTo'
  | 'putBack'

export class TakingOver {
  readonly work: Deck
  readonly mine: DeckReader
  readonly context: Context
  readonly #edits: StoredEdit[] = []
  readonly #notes = new Set<string>()
  readonly #asks = new Map<string, Asked>()
  readonly #twins = new Set<Place>()
  constructor(mine: DeckReader, work: Deck, how: { readonly now: string; readonly ids: Context['ids'] }) {
    this.mine = mine
    this.work = work
    this.context = { ids: how.ids, now: how.now, author: 'office', linked: () => undefined, upload: () => undefined }
  }
  get told(): CameBack {
    return { edits: this.#edits, asks: [...this.#asks.values()], twins: [...this.#twins], notes: [...this.#notes] }
  }
  readonly note = (text: string): void => {
    this.#notes.add(text)
  }
  readonly ask = (at: string, why: string): void => {
    const place = placeFrom(at),
      key = `${at} ${why}`
    if (!this.#asks.has(key))
      this.#asks.set(key, { place, shownAt: shownAt(this.mine, place) ?? 'a place that is gone', why })
  }
  readonly twin = (at: string): void => {
    this.#twins.add(placeFrom(at))
  }
  readonly put = (edit: Ordinary, changes: readonly DeckChange[], where: string): boolean => {
    if (changes.length === 0) return false
    const why = this.direct(putBack, { changes }, edit)
    if (why !== undefined) this.note(`A change at ${where} was not taken over. ${why}`)
    return why === undefined
  }
  readonly request = (
    edit: ListedEdit<DeckReader, Deck>,
    input: Readonly<Record<string, unknown>>,
  ): string | undefined => {
    const prepared = edit.prepare(this.work, input, this.context)
    if (isRefusal(prepared)) return prepared.message
    const done = prepared.run(this.work)
    if (isRefusal(done)) return done.message
    this.#edits.push({ edit: prepared.edit, version: prepared.version, recorded: prepared.recorded })
    return undefined
  }
  readonly direct = (step: AnyStep<DeckReader, Deck>, recorded: unknown, name = step.name): string | undefined => {
    const prepared = step.confirm(this.work, recorded)
    if (isRefusal(prepared)) return prepared.message
    const done = prepared.run(this.work)
    if (isRefusal(done)) return done.message
    this.#edits.push({ edit: name, version: prepared.version, recorded: prepared.recorded })
    return undefined
  }
  readonly putMargin = (change: {
    readonly [kind in 'comments' | 'sources']?: readonly { readonly id: string; readonly at: string }[]
  }): void => {
    const moved = (list: 'comments' | 'sources') =>
      (change[list] ?? []).flatMap(({ id, at }) => {
        const found = this.work.margin[list].find((x) => x.id === id)
        return found === undefined ? [] : [{ id, to: { ...found, at: readUserText(at) } }]
      })
    const recorded = { comments: moved('comments'), sources: moved('sources') }
    if (recorded.comments.length + recorded.sources.length > 0 && this.direct(putMarginBack, recorded) !== undefined)
      this.note('A comment could not follow the shape that it belongs to')
  }
}
export interface Pointing {
  readonly id: string
  readonly at: string
  readonly what: 'a linked number' | 'a linked chart' | 'a source' | 'a comment'
}
export const pointingIn = ({ links, sources, comments }: MarginReader): readonly Pointing[] => [
  ...links.map((l): Pointing => ({
    id: l.id,
    at: l.at,
    what: l.kind === 'embeds' ? 'a linked chart' : 'a linked number',
  })),
  ...sources.map((s): Pointing => ({ id: s.id, at: s.at, what: 'a source' })),
  ...comments.map((c): Pointing => ({ id: c.id, at: c.at, what: 'a comment' })),
]

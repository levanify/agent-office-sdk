import type { Draft, NotTaken } from '@office/core'
import type { DeckView } from './deck-view.ts'
import type { Typed } from './states/questions.ts'

interface Beginning { readonly at: string; readonly was: string; readonly finish: () => void; readonly refused: (typed: Typed, why: NotTaken) => void }
export class TypedDraft {
  readonly #at: string
  readonly #draft: Draft
  #text = ''
  constructor(view: DeckView, { at, was, finish, refused }: Beginning) {
    this.#at = at
    this.#draft = view.host.begin({ place: at.split('/').slice(0, 2).join('/'), was, finish, refused: (why) => { refused(this.typed, why) } })
  }
  get typed(): Typed { return { at: this.#at, text: this.#text, draft: this.#draft } }
  readonly become = (whole: string, text: string): void => { this.#text = text; this.#draft.typed(whole) }
  readonly fitted = (): void => { this.#draft.fitted() }
  readonly cancel = (): void => { this.#draft.cancel() }
}

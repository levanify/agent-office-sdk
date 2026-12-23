import type { Draft, Spot, Stretch } from '../states/writing.ts'
import { wholeLetter } from './steps.ts'
import type { WrittenText } from './written-text.ts'

export interface TypedWords {
  readonly over: Stretch
  readonly text: string
}
interface Written extends TypedWords {
  readonly typed: TypedWords
}
export class LastDraft {
  #draft: Draft | undefined
  readonly keep = (draft: Draft | undefined): void => {
    this.#draft = draft
  }
  readonly written = (saved: Pick<WrittenText, 'textOf'>, over: Stretch, text: string): Written => {
    const draft = this.#draft
    this.#draft = undefined
    if (draft === undefined) return { over, text, typed: { over, text } }
    const at = (offset: number): Spot => ({ block: draft.block, at: offset }),
      old = (saved.textOf(draft.block) ?? '').slice(draft.from, draft.to),
      alike = draft.to - over.to.at,
      isCut = (words: string, tail: number): boolean => wholeLetter(words, words.length - tail) !== words.length - tail
    let tail = alike
    while (tail > 0 && (isCut(old, tail) || isCut(draft.text, tail))) tail--
    return {
      over: { from: over.from, to: at(draft.to - tail) },
      text: text + draft.text.slice(draft.text.length - alike, draft.text.length - tail),
      typed: { over: { from: at(draft.from), to: at(draft.to) }, text: draft.text },
    }
  }
}

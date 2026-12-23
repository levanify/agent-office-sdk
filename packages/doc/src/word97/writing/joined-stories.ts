import { Bytes } from './bytes.ts'
import type { StoryName } from '../file-head.ts'
import type { FieldLetter, ParagraphStretch, StoryLetters, Stretch } from './story-letters.ts'

export interface JoinedStory {
  readonly start: number
  readonly length: number
  readonly pages: readonly number[]
  readonly fields: readonly FieldLetter[]
}
export class JoinedStories {
  readonly #text = new Bytes()
  readonly #runs: Stretch[] = []
  readonly #paragraphs: ParagraphStretch[] = []
  readonly #stories = new Map<StoryName, JoinedStory>()
  get length(): number {
    return this.#text.length / 2
  }
  get text(): Uint8Array {
    return this.#text.done()
  }
  get runs(): readonly Stretch[] {
    return this.#runs
  }
  get paragraphs(): readonly ParagraphStretch[] {
    return this.#paragraphs
  }
  story(name: StoryName): JoinedStory {
    return this.#stories.get(name) ?? { start: this.length, length: 0, pages: [], fields: [] }
  }
  addMark(mark: StoryLetters): void {
    this.#join(mark)
  }
  add(name: StoryName, parts: readonly StoryLetters[]): void {
    const start = this.length,
      pages: number[] = [],
      fields: FieldLetter[] = []
    for (const part of parts) {
      const at = this.#join(part)
      pages.push(at - start)
      for (const one of part.fields) fields.push({ ...one, at: one.at + at - start })
    }
    this.#stories.set(name, { start, length: this.length - start, pages, fields })
  }
  #join(part: StoryLetters): number {
    const at = this.length
    this.#text.add(part.text)
    for (const one of part.runs) this.#runs.push({ ...one, from: one.from + at, to: one.to + at })
    for (const one of part.paragraphs) this.#paragraphs.push({ ...one, from: one.from + at, to: one.to + at })
    return at
  }
}

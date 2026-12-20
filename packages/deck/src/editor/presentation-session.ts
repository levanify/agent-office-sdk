import type { PresentationChannel } from './remote-show.ts'
import { audienceMark, refuse, type AudienceMark, type Refusal } from '@office/core'

export interface ShowState {
  readonly revision: number
  readonly slide: string
  readonly previous: string | undefined
  readonly next: string | undefined
  readonly black: boolean
}
export type ShowCommand = { readonly revision: number } & (AudienceMark | { readonly action: 'jump'; readonly slide: string } | { readonly action: 'next' | 'previous' | 'black' | 'show' | 'exit' })
const inactive = (): Refusal => refuse('not_allowed', 'Start Presenter view in the deck to authorize a show')

export class PresentationSession {
  readonly channel: PresentationChannel | undefined
  constructor(channel?: PresentationChannel) { this.channel = channel }
  #mark: ((input: AudienceMark) => void) | undefined
  #revision = 0
  #slides: readonly string[] = []
  #state: ShowState | undefined
  #publish: ((state: ShowState | undefined) => void) | undefined
  begin(slides: readonly string[], slide: string, publish: (state: ShowState | undefined) => void, mark?: (input: AudienceMark) => void): () => void {
    this.#close()
    if (!slides.includes(slide)) return () => undefined
    const push = (state: ShowState | undefined): void => publish(state)
    this.#slides = [...slides]
    this.#mark = mark
    this.#publish = push
    this.#move(slide, false)
    return () => { if (this.#publish === push) this.#close() }
  }
  read(): ShowState | Refusal { return this.#state ?? inactive() }
  send(command: ShowCommand): ShowState | Refusal | undefined {
    const state = this.#state
    if (state === undefined) return inactive()
    if (command.revision !== state.revision) return refuse('changed_since', 'Read the current slide before continuing')
    switch (command.action) {
      case 'laser': case 'ink': case 'erase': {
        if (state.black || this.#mark === undefined) return refuse('not_allowed', 'Show a slide in a window that supports drawing')
        const { revision: _, ...input } = command, mark = audienceMark.safeParse(input)
        if (!mark.success) return refuse('invalid', 'Use points between zero and one inside the slide')
        this.#mark(mark.data)
        return this.#move(state.slide, false)
      }
      case 'exit': this.#close(); return undefined
      case 'black': case 'show': return this.#move(state.slide, command.action === 'black')
      case 'jump': return this.#move(command.slide, false)
      case 'next': return this.#move(state.next, false)
      case 'previous': return this.#move(state.previous, false)
      default: return refuse('invalid', 'Choose a presentation command')
    }
  }
  #move(slide: string | undefined, black: boolean): ShowState | Refusal {
    if (slide === undefined || !this.#slides.includes(slide)) return refuse('invalid', 'Choose a visible slide in this show')
    const index = this.#slides.indexOf(slide)
    const state = { slide, previous: this.#slides[index - 1], next: this.#slides[index + 1], black, revision: ++this.#revision }
    this.#state = state
    this.#publish?.(state)
    return state
  }
  #close(): void {
    const publish = this.#publish
    this.#mark = undefined
    this.#publish = undefined
    this.#state = undefined
    this.#slides = []
    publish?.(undefined)
  }
}

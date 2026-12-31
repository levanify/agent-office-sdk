import { Result } from 'effect'
import type { PresentationChannel } from './remote-show.ts'
import { readAs, audienceMark, refuse, type AudienceMark, type Refusal } from '@office/core'

interface Playback {
  readonly duration: (slide: string) => number | undefined
  readonly now: () => number
  readonly after: (delay: number, work: () => void) => () => void
}
export interface ShowState {
  readonly playback: 'playing' | 'looping' | 'paused' | 'stopped'
  readonly revision: number
  readonly slide: string
  readonly previous: string | undefined
  readonly next: string | undefined
  readonly black: boolean
}
export type ShowCommand = { readonly revision: number } & (
  | AudienceMark
  | { readonly action: 'jump'; readonly slide: string }
  | { readonly action: 'play' | 'pause' | 'loop' | 'next' | 'previous' | 'black' | 'show' | 'exit' }
)
const inactive = (): Refusal => refuse('not_allowed', 'Start Presenter view in the deck to authorize a show')

export class PresentationSession {
  readonly channel: PresentationChannel | undefined
  constructor(channel?: PresentationChannel) {
    this.channel = channel
  }
  #mark: ((input: AudienceMark) => void) | undefined
  #clock: Playback | undefined
  #alarm: { readonly cancel: () => void; readonly due: number } | undefined
  #remaining: number | undefined
  #revision = 0
  #slides: readonly string[] = []
  #state: ShowState | undefined
  #publish: ((state: ShowState | undefined) => void) | undefined
  begin(
    slides: readonly string[],
    slide: string,
    publish: (state: ShowState | undefined) => void,
    mark?: (input: AudienceMark) => void,
    clock?: Playback,
  ): () => void {
    this.#close()
    if (!slides.includes(slide)) return () => undefined
    const push = (state: ShowState | undefined): void => publish(state)
    this.#slides = [...slides]
    this.#clock = clock
    this.#mark = mark
    this.#publish = push
    this.#move(slide, false)
    return () => {
      if (this.#publish === push) this.#close()
    }
  }
  read(): ShowState | Refusal {
    return this.#state ?? inactive()
  }
  send(command: ShowCommand): ShowState | Refusal | undefined {
    const state = this.#state
    if (state === undefined) return inactive()
    if (command.revision !== state.revision) return refuse('changed_since', 'Read the current slide before continuing')
    switch (command.action) {
      case 'play':
      case 'loop': {
        if (state.black || this.#clock === undefined)
          return refuse('not_allowed', 'Show a slide in a timed presentation')
        const delay = this.#remaining ?? this.#clock.duration(state.slide)
        if (delay === undefined) return refuse('invalid', 'Set a time for this slide to play it automatically')
        return this.#move(state.slide, false, command.action === 'loop' ? 'looping' : 'playing', delay)
      }
      case 'pause': {
        if (this.#clock === undefined || this.#alarm === undefined) return refuse('invalid', 'Start playback first')
        return this.#move(state.slide, false, 'paused', Math.max(0, this.#alarm.due - this.#clock.now()))
      }
      case 'laser':
      case 'ink':
      case 'erase': {
        if (state.black || this.#mark === undefined)
          return refuse('not_allowed', 'Show a slide in a window that supports drawing')
        const { revision: _, ...input } = command,
          mark = readAs(audienceMark, input)
        if (Result.isFailure(mark)) return refuse('invalid', 'Use points between zero and one inside the slide')
        this.#mark(mark.success)
        return this.#notify({ ...state, revision: ++this.#revision })
      }
      case 'exit':
        this.#close()
        return undefined
      case 'black':
      case 'show':
        return this.#move(state.slide, command.action === 'black')
      case 'jump':
        return this.#move(command.slide, false)
      case 'next':
        return this.#move(state.next, false)
      case 'previous':
        return this.#move(state.previous, false)
      default:
        return refuse('invalid', 'Choose a presentation command')
    }
  }
  #move(
    slide: string | undefined,
    black: boolean,
    playback: ShowState['playback'] = 'stopped',
    delay?: number,
  ): ShowState | Refusal {
    if (slide === undefined || !this.#slides.includes(slide))
      return refuse('invalid', 'Choose a visible slide in this show')
    const index = this.#slides.indexOf(slide)
    this.#cancel()
    if (playback === 'paused') this.#remaining = delay
    else if (delay !== undefined && this.#clock !== undefined) {
      const clock = this.#clock,
        due = clock.now() + delay
      const cancel = clock.after(delay, () => {
        if (this.#alarm?.cancel !== cancel) return
        const next = this.#slides[index + 1] ?? (playback === 'looping' ? this.#slides[0] : undefined)
        if (next === undefined) {
          this.#move(slide, false)
          return
        }
        const duration = clock.duration(next)
        this.#move(next, false, duration === undefined ? 'stopped' : playback, duration)
      })
      this.#alarm = { cancel, due }
    }
    return this.#notify({
      playback,
      slide,
      previous: this.#slides[index - 1],
      next: this.#slides[index + 1],
      black,
      revision: ++this.#revision,
    })
  }
  #cancel(): void {
    this.#alarm?.cancel()
    this.#alarm = undefined
    this.#remaining = undefined
  }
  #notify(state: ShowState): ShowState {
    this.#state = state
    this.#publish?.(state)
    return state
  }
  #close(): void {
    const publish = this.#publish
    this.#cancel()
    this.#clock = undefined
    this.#mark = undefined
    this.#publish = undefined
    this.#state = undefined
    this.#slides = []
    publish?.(undefined)
  }
}

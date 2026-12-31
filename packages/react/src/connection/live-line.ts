import { Effect, Result } from 'effect'
import { readAs, FromServer, type FromBrowser, type LineState } from '@office/core'
import { type Lifetime } from '@office/draw/editor'
import { OneAtATime } from '@office/draw/editor/effect'
import { readJson } from './calls.ts'
import type { Door, Line } from './door.ts'
import { isPassing, unreadable, type Failure } from './failure.ts'
import { settled, type Work } from './page-runner.ts'

export interface LiveParts {
  readonly door: Door
  readonly life: Lifetime
  readonly ticket: Work<string>
  readonly hello: (ticket: string) => FromBrowser
  readonly heard: (message: FromServer) => void
  readonly moved: (state: LineState) => void
  readonly failed: (failure: Failure) => void
  readonly waitsForAnswer: () => boolean
}

const pauses: readonly number[] = [200, 800, 2_000, 4_000, 8_000]
const patience = 8_000
const whileLookedAfter = 5_000
const known: Readonly<Record<FromServer['kind'], true>> = {
  welcome: true,
  changed: true,
  refused: true,
  held: true,
  holding: true,
  people: true,
  watching: true,
  now: true,
  files: true,
  closed: true,
}

export class LiveLine {
  readonly #parts: LiveParts
  #line: Line | undefined
  #isWelcome = false
  #try = 0
  #attempt = 0
  #nowEvery: number | undefined
  readonly #going: OneAtATime
  readonly #quiet: OneAtATime
  readonly #silent: OneAtATime
  constructor(parts: LiveParts) {
    this.#parts = parts
    this.#going = new OneAtATime(parts.life)
    this.#quiet = new OneAtATime(parts.life)
    this.#silent = new OneAtATime(parts.life)
    parts.life.until(() => {
      this.#drop()
    })
    parts.life.until(
      parts.door.whenBack(() => {
        if (this.#line === undefined) this.dial()
      }),
    )
  }
  get open(): boolean {
    return this.#line !== undefined
  }
  get isWelcome(): boolean {
    return this.#isWelcome
  }

  dial(): void {
    const wasWelcome = this.#isWelcome
    this.#drop()
    if (!this.#parts.life.open) return
    if (wasWelcome) this.#parts.moved('connecting')
    const attempt = this.#attempt
    const current = (): boolean => this.#attempt === attempt && this.#parts.life.open
    const reach = Effect.map(this.#parts.ticket, (ticket) => {
      const line = this.#parts.door.dial('/live', {
        opened: () => {
          if (current()) line.send(JSON.stringify(this.#parts.hello(ticket)))
        },
        said: (text) => {
          if (current()) this.#hear(text)
        },
        ended: () => {
          if (current()) this.#lost('offline')
        },
      })
      this.#line = line
      this.#listen()
    })
    this.#going.start(
      Effect.catchTag(settled(reach), 'Failure', (failure) =>
        Effect.sync(() => {
          this.#noTicket(failure)
        }),
      ),
    )
  }
  #noTicket(failure: Failure): void {
    if (failure.reason === 'maintenance') this.#lost('maintenance')
    else if (isPassing(failure)) this.#lost('offline')
    else this.#parts.failed(failure)
  }
  send(message: FromBrowser): void {
    if (!this.#isWelcome) return
    this.#line?.send(JSON.stringify(message))
    this.#listen()
  }
  welcomed(nowEvery: number | undefined): void {
    this.#isWelcome = true
    this.#try = 0
    this.#nowEvery = nowEvery
    this.#hearsOn()
    this.#parts.moved('connected')
  }
  closedBy(why: 'maintenance' | 'moved'): void {
    if (why === 'moved') this.dial()
    else this.#lost('maintenance')
  }

  #lost(state: LineState): void {
    this.#drop()
    this.#parts.moved(state)
    const pause = pauses[Math.min(this.#try, pauses.length - 1)] ?? patience
    this.#try++
    this.#going.start(
      this.#after(state === 'maintenance' ? whileLookedAfter : pause, () => {
        this.dial()
      }),
    )
  }
  #after(milliseconds: number, go: () => void): Effect.Effect<void> {
    return Effect.delay(Effect.sync(go), milliseconds)
  }
  #drop(): void {
    this.#attempt++
    this.#going.stop()
    this.#quiet.stop()
    this.#silent.stop()
    this.#nowEvery = undefined
    this.#line?.close()
    this.#line = undefined
    this.#isWelcome = false
  }
  #hear(text: string): void {
    this.#hearsOn()
    const said = readJson(text),
      message = readAs(FromServer, said)
    if (
      Result.isFailure(message) &&
      typeof said === 'object' &&
      said !== null &&
      'kind' in said &&
      !(String(said.kind) in known)
    )
      return
    if (Result.getOrUndefined(message)?.kind !== 'now') this.#quiet.stop()
    if (Result.isSuccess(message)) this.#parts.heard(message.success)
    else this.#parts.failed(unreadable())
    this.#listen()
  }
  #hearsOn(): void {
    this.#silent.stop()
    if (this.#nowEvery !== undefined)
      this.#silent.start(
        this.#after(2 * this.#nowEvery, () => {
          this.#lost('offline')
        }),
      )
  }
  #listen(): void {
    if (this.#line === undefined || this.#quiet.running || !this.#parts.waitsForAnswer()) return
    this.#quiet.start(
      this.#after(patience, () => {
        if (this.#parts.waitsForAnswer()) this.#lost('offline')
      }),
    )
  }
}

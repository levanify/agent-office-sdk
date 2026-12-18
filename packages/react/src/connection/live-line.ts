import { FromServer, type FromBrowser } from '@office/core'
import type { Lifetime } from '@office/draw/editor'
import { readJson } from './calls.ts'
import type { Door, Line } from './door.ts'
import { report, unreadable, type Failure } from './failure.ts'

export type LineState = 'connecting' | 'connected' | 'offline' | 'maintenance'
export interface LiveParts {
  readonly door: Door
  readonly life: Lifetime
  readonly ticket: () => Promise<string>
  readonly hello: (ticket: string) => FromBrowser
  readonly heard: (message: FromServer) => void
  readonly moved: (state: LineState) => void
  readonly failed: (failure: Failure) => void
  readonly waitsForAnswer: () => boolean
}

const pauses: readonly number[] = [200, 800, 2_000, 4_000, 8_000]
const patience = 8_000
const whileLookedAfter = 5_000
const known: Readonly<Record<FromServer['kind'], true>> = { welcome: true, changed: true, refused: true, held: true, holding: true, people: true, watching: true, files: true, closed: true }

export class LiveLine {
  readonly #parts: LiveParts
  #line: Line | undefined
  #isWelcome = false
  #try = 0
  #attempt = 0
  #quiet: (() => void) | undefined
  #next: (() => void) | undefined
  constructor(parts: LiveParts) {
    this.#parts = parts
    parts.life.until(() => { this.#drop() })
    parts.life.until(parts.door.whenBack(() => { if (this.#line === undefined) this.dial() }))
  }
  get open(): boolean { return this.#line !== undefined }
  get isWelcome(): boolean { return this.#isWelcome }

  dial(): void {
    this.#drop()
    if (!this.#parts.life.open) return
    const attempt = this.#attempt
    const current = (): boolean => this.#attempt === attempt && this.#parts.life.open
    this.#parts.ticket().then((ticket) => {
      if (!current()) return
      const line = this.#parts.door.dial('/live', {
        opened: () => { if (current()) line.send(JSON.stringify(this.#parts.hello(ticket))) },
        said: (text) => { if (current()) this.#hear(text) },
        ended: () => { if (current()) this.#lost('offline') },
      })
      this.#line = line
      this.#listen()
    }).catch((error: unknown) => { report(error, (failure) => { if (current()) this.#noTicket(failure) }) })
  }
  #noTicket(failure: Failure): void {
    if (failure.reason === 'maintenance') this.#lost('maintenance')
    else if (failure.reason === 'offline' || failure.reason === 'server') this.#lost('offline')
    else this.#parts.failed(failure)
  }
  send(message: FromBrowser): void {
    if (!this.#isWelcome) return
    this.#line?.send(JSON.stringify(message))
    this.#listen()
  }
  welcomed(): void { this.#isWelcome = true; this.#try = 0; this.#parts.moved('connected') }
  closedBy(why: 'maintenance' | 'moved'): void {
    if (why === 'moved') { this.#parts.moved('connecting'); this.dial() } else this.#lost('maintenance')
  }

  #lost(state: LineState): void {
    this.#drop()
    this.#parts.moved(state)
    const pause = pauses[Math.min(this.#try, pauses.length - 1)] ?? patience
    this.#try++
    this.#next = this.#parts.life.after(state === 'maintenance' ? whileLookedAfter : pause, () => { this.dial() })
  }
  #drop(): void {
    this.#attempt++
    this.#next?.()
    this.#quiet?.()
    this.#quiet = undefined
    this.#line?.close()
    this.#line = undefined
    this.#isWelcome = false
  }
  #hear(text: string): void {
    this.#quiet?.()
    this.#quiet = undefined
    const said = readJson(text), message = FromServer.safeParse(said)
    if (message.success) this.#parts.heard(message.data)
    else if (typeof said === 'object' && said !== null && 'kind' in said && !(String(said.kind) in known)) return
    else this.#parts.failed(unreadable())
    this.#listen()
  }
  #listen(): void {
    if (this.#line === undefined || this.#quiet !== undefined || !this.#parts.waitsForAnswer()) return
    this.#quiet = this.#parts.life.after(patience, () => { this.#quiet = undefined; if (this.#parts.waitsForAnswer()) this.#lost('offline') })
  }
}

import { contractVersion } from '@office/core'
import { Lifetime } from '@office/draw/editor'
import type { Door } from './door.ts'
import type { Work } from './page-runner.ts'
import { LiveLine } from './live-line.ts'

export class LibraryLine {
  readonly #door: Door
  readonly #ticket: Work<string>
  readonly #changed: (workspaces: readonly string[]) => void
  #life: Lifetime | undefined
  #connected = false
  constructor(door: Door, ticket: Work<string>, changed: (workspaces: readonly string[]) => void) {
    this.#door = door
    this.#ticket = ticket
    this.#changed = changed
  }

  get connected(): boolean {
    return this.#connected
  }
  readonly watch = (): void => {
    if (this.#life !== undefined) return
    const life = new Lifetime(),
      line: LiveLine = new LiveLine({
        door: this.#door,
        life,
        ticket: this.#ticket,
        hello: (ticket) => ({ kind: 'watch', version: contractVersion, ticket }),
        failed: this.rest,
        waitsForAnswer: () => !this.#connected,
        moved: (state) => {
          this.#connected = state === 'connected'
        },
        heard: (message) => {
          if (message.kind === 'watching') {
            line.welcomed(message.nowEvery)
            this.#changed([])
          } else if (message.kind === 'files') this.#changed(message.workspaces)
          else if (message.kind === 'closed') {
            if (message.why === 'maintenance') line.closedBy('maintenance')
            else {
              this.rest()
              this.#changed([])
            }
          }
        },
      })
    this.#life = life
    line.dial()
  }
  readonly rest = (): void => {
    this.#life?.close()
    this.#life = undefined
    this.#connected = false
  }
}

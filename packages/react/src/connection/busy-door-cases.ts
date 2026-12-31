import { Effect } from 'effect'
import type { FromServer } from '@office/core'
import { Lifetime } from '@office/draw/editor'
import { Calls } from './calls.ts'
import type { Door, Heard } from './door.ts'
import type { SmallServer } from './small-server-cases.ts'
import { Wire } from './wire.ts'

export class BusyDoor {
  readonly wire: Wire
  readonly #hides: number
  #timesAsked = 0
  #heard: Heard | undefined
  constructor(server: SmallServer, id: string, hides = 0) {
    const inner = server.doorFor(id, id),
      door: Door = {
        ask: (asked) =>
          Effect.map(inner.ask(asked), (answered) => {
            if (asked.path !== '/v1/edit') return answered
            this.#timesAsked++
            if (this.#timesAsked > this.#hides) return answered
            const body = '{"error":{"refused":"again","message":"Try again in a minute"}}'
            return { ...answered, status: 503, text: () => body }
          }),
        dial: (path, heard) => {
          this.#heard = heard
          return inner.dial(path, heard)
        },
        whenBack: inner.whenBack,
      }
    this.#hides = hides
    this.wire = new Wire(door, new Calls(door, new Lifetime(), () => undefined), Effect.succeed('t'))
  }
  get timesAsked(): number {
    return this.#timesAsked
  }
  readonly say = (message: FromServer): void => {
    this.#heard?.said(JSON.stringify(message))
  }
}

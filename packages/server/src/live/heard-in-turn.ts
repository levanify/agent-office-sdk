import { Effect, Semaphore } from 'effect'
import type { Trouble } from '../artifacts/trouble.ts'
import { limits } from '../access/limits.data.ts'
import type { Arrival } from '../access/right-to-change.ts'
import { reporting } from '../store/db/trouble.ts'
import { aside } from '../store/together/going.ts'
import type { Rooms } from './rooms.ts'

export class HeardInTurn {
  readonly #rooms: Rooms
  readonly #number: string
  readonly #queue = Semaphore.makeUnsafe(1)
  #waiting = 0
  constructor(rooms: Rooms) {
    this.#rooms = rooms
    this.#number = String(rooms.nextNumber())
  }
  said(hear: (arrival: Arrival) => Effect.Effect<void, Trouble>, end: () => void): void {
    if (
      ++this.#waiting > limits.atOnce.messagesWaitingOnOneLine ||
      !this.#rooms.pace.isWithin('messagesOnOneLine', this.#number)
    ) {
      end()
      return
    }
    const { report, right } = this.#rooms.world,
      arrival = right.arrival()
    const heard = hear(arrival).pipe(
      reporting((error) => {
        report(error)
        end()
      }),
      Effect.ensuring(
        Effect.sync(() => {
          this.#waiting--
        }),
      ),
    )
    aside(report, this.#queue.withPermit(heard))
  }
  settled(): Effect.Effect<void> {
    return this.#queue.withPermit(Effect.void)
  }
}

import { limits } from '../access/limits.data.ts'
import type { Arrival } from '../access/right-to-change.ts'
import type { Rooms } from './rooms.ts'

export class HeardInTurn {
  readonly #rooms: Rooms
  readonly #number: string
  #queue: Promise<void> = Promise.resolve()
  #waiting = 0
  constructor(rooms: Rooms) {
    this.#rooms = rooms
    this.#number = String(rooms.nextNumber())
  }
  said(hear: (arrival: Arrival) => Promise<void>, end: () => void): void {
    if (
      ++this.#waiting > limits.atOnce.messagesWaitingOnOneLine ||
      !this.#rooms.pace.isWithin('messagesOnOneLine', this.#number)
    ) {
      end()
      return
    }
    const { report, right } = this.#rooms.world,
      arrival = right.arrival()
    this.#queue = this.#queue
      .then(() => hear(arrival))
      .catch((error: unknown) => {
        report(error)
        end()
      })
      .finally(() => {
        this.#waiting--
      })
  }
  settled(): Promise<void> {
    return this.#queue
  }
}

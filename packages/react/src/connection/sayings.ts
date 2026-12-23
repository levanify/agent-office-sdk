import type { Lifetime } from '@office/draw/editor'
import { Failure, report } from './failure.ts'
import type { Outcome } from './library.ts'
import type { Store } from './store.ts'

export interface Saying {
  readonly id: number
  readonly message: string
  readonly back: (() => void) | undefined
}
const shortly = 7_000
const toThinkAgain = 20_000
const mostAtOnce = 100

export class Sayings {
  readonly #now: Store<readonly Saying[]>
  readonly #life: Lifetime
  readonly #takeBack: (of: readonly string[], what: string) => Promise<void>
  #said = 0

  constructor(
    now: Store<readonly Saying[]>,
    life: Lifetime,
    takeBack: (of: readonly string[], what: string) => Promise<void>,
  ) {
    this.#now = now
    this.#life = life
    this.#takeBack = takeBack
  }
  readonly say = (message: string): void => {
    this.#tell(message, shortly)
  }
  readonly sayMoved = (message: string, outcomes: Outcome | readonly Outcome[]): void => {
    const all = [outcomes].flat(),
      changes = all.flatMap(({ change }) => (change === undefined ? [] : [change]))
    if (changes.length === 0 || changes.length < all.length) this.say(message)
    else this.#tell(message, toThinkAgain, changes)
  }
  #tell(message: string, stays: number, changes?: readonly string[]): void {
    const id = ++this.#said,
      close = (): void => {
        this.#now.put(this.#now.view().filter((saying) => saying.id !== id))
      }
    const back =
      changes === undefined
        ? undefined
        : (): void => {
            close()
            void this.#putBack(changes, message)
          }
    this.#now.put([...this.#now.view(), { id, message, back }])
    this.#life.after(stays, close)
  }
  async #putBack(changes: readonly string[], what: string): Promise<void> {
    try {
      for (let at = 0; at < changes.length; at += mostAtOnce)
        await this.#takeBack(changes.slice(at, at + mostAtOnce), what)
    } catch (error) {
      report(error, (failure: Failure) => {
        if (failure.reason !== 'someone_else' && failure.reason !== 'closed') this.say(failure.message)
      })
    }
  }
}

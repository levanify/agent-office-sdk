import { Effect } from 'effect'
import { type Lifetime } from '@office/draw/editor'
import { begin } from '@office/draw/editor/effect'
import { settled, type Work } from './page-runner.ts'
import type { Store } from './store.ts'

export interface Saying {
  readonly id: number
  readonly message: string
}
export type WaysBack = ReadonlyMap<number, () => void>
const shortly = 7_000
const toThinkAgain = 20_000
const mostAtOnce = 100

export class Sayings {
  readonly #now: Store<readonly Saying[]>
  readonly #life: Lifetime
  readonly waysBack: Store<WaysBack>
  readonly #takeBack: (of: readonly string[], what: string) => Work<unknown>
  #said = 0

  constructor(
    now: Store<readonly Saying[]>,
    waysBack: Store<WaysBack>,
    life: Lifetime,
    takeBack: (of: readonly string[], what: string) => Work<unknown>,
  ) {
    this.#now = now
    this.waysBack = waysBack
    this.#life = life
    this.#takeBack = takeBack
  }
  readonly say = (message: string): void => {
    this.#tell(message, shortly)
  }
  readonly sayMoved = (message: string, changes: readonly string[]): void => {
    if (changes.length === 0) this.say(message)
    else this.#tell(message, toThinkAgain, changes)
  }
  #tell(message: string, stays: number, changes?: readonly string[]): void {
    const id = ++this.#said,
      close = (): void => {
        this.#now.put(this.#now.view().filter((saying) => saying.id !== id))
        if (changes !== undefined) this.waysBack.put(new Map([...this.waysBack.view()].filter(([one]) => one !== id)))
      }
    if (changes !== undefined)
      this.waysBack.put(
        new Map([
          ...this.waysBack.view(),
          [
            id,
            () => {
              close()
              begin(this.#putBack(changes, message))
            },
          ],
        ]),
      )
    this.#now.put([...this.#now.view(), { id, message }])
    begin(Effect.delay(Effect.sync(close), stays), this.#life)
  }
  #putBack(changes: readonly string[], what: string): Effect.Effect<void> {
    const parts = Array.from({ length: Math.ceil(changes.length / mostAtOnce) }, (_, at) =>
      changes.slice(at * mostAtOnce, (at + 1) * mostAtOnce),
    )
    return Effect.catchTag(
      settled(Effect.forEach(parts, (part) => this.#takeBack(part, what), { discard: true })),
      'Failure',
      (failure) =>
        Effect.sync(() => {
          if (failure.reason !== 'someone_else' && failure.reason !== 'closed') this.say(failure.message)
        }),
    )
  }
}

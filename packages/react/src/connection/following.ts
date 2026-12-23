import type { Outcome } from './library.ts'
import type { Store } from './store.ts'

export interface ToApprove {
  readonly ids: string
  readonly after: () => void
  readonly left: () => void
}

export class Following {
  readonly #asked: Store<readonly ToApprove[]>
  readonly #approved = new Map<string, string>()

  constructor(asked: Store<readonly ToApprove[]>) {
    this.#asked = asked
  }
  readonly follow = (
    outcomes: Outcome | readonly Outcome[],
    after: (changes: readonly string[]) => void,
    left: () => void = () => undefined,
  ): void => {
    const all = [outcomes].flat(),
      made = all.flatMap(({ change }) => (change === undefined ? [] : [change])),
      waiting = all.flatMap(({ approval }) => (approval === undefined ? [] : [approval]))
    const taken = (): readonly string[] =>
        waiting.flatMap((id) => {
          const change = this.#approved.get(id)
          this.#approved.delete(id)
          return change === undefined ? [] : [change]
        }),
      finish = (): void => {
        const changes = [...made, ...taken()]
        after(changes.length === all.length ? changes : [])
      }
    if (waiting.length === 0) finish()
    else this.#asked.put([...this.#asked.view(), { ids: waiting.join(' '), after: finish, left }])
  }
  approved(id: string, change: string): void {
    if (this.#asked.view().some(({ ids }) => ids.split(' ').includes(id))) this.#approved.set(id, change)
  }
}

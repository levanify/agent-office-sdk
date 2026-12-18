export class Store<T> {
  #now: T
  readonly #listeners = new Set<() => void>()
  readonly #first: (() => () => void) | undefined
  #last: (() => void) | undefined
  constructor(first: T, whileWatched?: () => () => void) { this.#now = first; this.#first = whileWatched }
  readonly view = (): T => this.#now
  readonly subscribe = (listener: () => void): (() => void) => {
    this.#listeners.add(listener)
    if (this.#listeners.size === 1) this.#last = this.#first?.()
    return () => {
      if (!this.#listeners.delete(listener) || this.#listeners.size > 0) return
      this.#last?.()
      this.#last = undefined
    }
  }
  readonly put = (next: T): void => {
    if (Object.is(next, this.#now)) return
    this.#now = next
    for (const listener of this.#listeners) listener()
  }
  get watched(): boolean { return this.#listeners.size > 0 }
}

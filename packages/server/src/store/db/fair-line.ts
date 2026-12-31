import { Effect } from 'effect'
export interface Shares {
  readonly all: number
  readonly each: readonly number[]
}
export const sharesOf = (all: number, shares: readonly number[]): Shares => ({
  all,
  each: shares.map((share) => Math.max(1, Math.ceil(all * share))),
})
interface Waiting {
  readonly whose: readonly string[]
  readonly go: () => void
}

export class FairLine {
  readonly #shares: Shares
  readonly #running = new Map<string, number>()
  readonly #waiting = new Set<Waiting>()
  readonly #lastTurn = new Map<string, number>()
  #turns = 0
  #busy = 0
  #isOpen = false
  constructor(shares: Shares) {
    this.#shares = shares
  }

  waiting(path: readonly string[] = []): number {
    return path.length === 0
      ? this.#waiting.size
      : [...this.#waiting].filter(({ whose }) => whose[path.length - 1] === path.join(' ')).length
  }
  turn(path: readonly string[]): Effect.Effect<Effect.Effect<void>> {
    return Effect.suspend(() => {
      const whose = path.map((_, i) => path.slice(0, i + 1).join(' ')),
        done = Effect.sync(() => {
          this.#end(whose)
        })
      if (this.#isOpen || this.#fits(whose)) {
        this.#begin(whose)
        return Effect.succeed(done)
      }
      return Effect.callback((resume) => {
        const waiting: Waiting = {
          whose,
          go: () => {
            resume(Effect.succeed(done))
          },
        }
        this.#waiting.add(waiting)
        return Effect.suspend(() => (this.#waiting.delete(waiting) ? Effect.void : done))
      })
    })
  }
  letAllGo(): void {
    this.#isOpen = true
    for (const { whose, go } of this.#waiting) {
      this.#begin(whose)
      go()
    }
    this.#waiting.clear()
  }
  #count(name: string): number {
    return this.#running.get(name) ?? 0
  }
  #fits(whose: readonly string[]): boolean {
    return (
      this.#busy < this.#shares.all &&
      whose.every((name, i) => this.#count(name) < (this.#shares.each[i] ?? this.#shares.all))
    )
  }
  #begin(whose: readonly string[]): void {
    this.#busy++
    this.#turns++
    for (const name of whose) {
      this.#running.set(name, this.#count(name) + 1)
      this.#lastTurn.set(name, this.#turns)
    }
  }
  #end(whose: readonly string[]): void {
    this.#busy--
    for (const name of whose) {
      const left = this.#count(name) - 1
      if (left > 0) this.#running.set(name, left)
      else this.#running.delete(name)
    }
    this.#next()
  }
  #goesBefore(a: Waiting, b: Waiting): boolean {
    for (const [i, name] of a.whose.entries()) {
      const other = b.whose[i] ?? '',
        fewer = this.#count(name) - this.#count(other),
        earlier = (this.#lastTurn.get(name) ?? 0) - (this.#lastTurn.get(other) ?? 0)
      if (fewer !== 0) return fewer < 0
      if (earlier !== 0) return earlier < 0
    }
    return false
  }
  #next(): void {
    if (this.#waiting.size === 0) this.#lastTurn.clear()
    let best: Waiting | undefined
    for (const one of this.#waiting)
      if (this.#fits(one.whose) && (best === undefined || this.#goesBefore(one, best))) best = one
    if (best === undefined) return
    this.#waiting.delete(best)
    this.#begin(best.whose)
    best.go()
  }
}

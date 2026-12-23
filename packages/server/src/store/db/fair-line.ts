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
  async turn(path: readonly string[]): Promise<() => void> {
    const whose = path.map((_, i) => path.slice(0, i + 1).join(' '))
    if (!this.#isOpen && !this.#fits(whose))
      await new Promise<void>((go) => {
        this.#waiting.add({ whose, go })
      })
    else this.#begin(whose)
    return () => {
      this.#end(whose)
    }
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
    for (const name of whose) this.#running.set(name, this.#count(name) + 1)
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
  #hasLess(a: Waiting, b: Waiting): boolean {
    for (const [i, name] of a.whose.entries()) {
      const less = this.#count(name) - this.#count(b.whose[i] ?? '')
      if (less !== 0) return less < 0
    }
    return false
  }
  #next(): void {
    let best: Waiting | undefined
    for (const one of this.#waiting)
      if (this.#fits(one.whose) && (best === undefined || this.#hasLess(one, best))) best = one
    if (best === undefined) return
    this.#waiting.delete(best)
    this.#begin(best.whose)
    best.go()
  }
}

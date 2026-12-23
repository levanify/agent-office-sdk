export class Losses {
  readonly #counts = new Map<string, number>()
  add(what: string, count = 1): void {
    this.#counts.set(what, (this.#counts.get(what) ?? 0) + count)
  }
  get notes(): readonly string[] {
    return [...this.#counts].map(
      ([what, count]) => `Left out of the conversion: ${what}${count === 1 ? '' : ` (${count})`}`,
    )
  }
}

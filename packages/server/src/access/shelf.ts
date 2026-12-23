interface Kept<T> {
  readonly organisation: string
  readonly expires: number
  readonly weight: number
  readonly value: T
}
interface Most {
  readonly entries: number
  readonly weight: number
}
interface Share extends Most {
  readonly oldest: string | undefined
}

export class Shelf<T> {
  readonly #kept = new Map<string, Kept<T>>()
  readonly #most: Most
  constructor(most: Most) {
    this.#most = most
  }
  at(key: string, now: number): T | undefined {
    const its = this.#kept.get(key)
    return its === undefined || its.expires <= now ? undefined : its.value
  }
  readonly keep = (key: string, its: Kept<T>, now: number): void => {
    for (const [name, { expires }] of this.#kept) if (expires <= now) this.#kept.delete(name)
    this.#kept.set(key, its)
    for (let next = this.#tooMuch(key); next !== undefined; next = this.#tooMuch(key)) this.#kept.delete(next)
  }
  #tooMuch(latest: string): string | undefined {
    const shares = new Map<string, Share>()
    let weight = 0
    for (const [name, its] of this.#kept) {
      const share = shares.get(its.organisation)
      shares.set(its.organisation, {
        entries: (share?.entries ?? 0) + 1,
        weight: (share?.weight ?? 0) + its.weight,
        oldest: share?.oldest ?? (name === latest ? undefined : name),
      })
      weight += its.weight
    }
    if (this.#kept.size <= this.#most.entries && weight <= this.#most.weight) return undefined
    const partOf = (share: Share): number =>
      Math.max(share.entries / this.#most.entries, share.weight / this.#most.weight)
    return [...shares.values()].filter(({ oldest }) => oldest !== undefined).sort((a, b) => partOf(b) - partOf(a))[0]
      ?.oldest
  }
}

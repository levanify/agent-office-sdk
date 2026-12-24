export class Choices {
  readonly #next: () => number
  constructor(next: () => number) {
    this.#next = next
  }
  chance(p: number): boolean {
    return this.#next() < p
  }
  whole(least: number, most: number): number {
    return least + Math.floor(this.#next() * (most - least + 1))
  }
  one<const T extends readonly [unknown, ...(readonly unknown[])]>(list: T): T[number] {
    return list[this.whole(0, list.length - 1)] ?? list[0]
  }
  maybe<T>(make: () => T, p = 0.4): T | undefined {
    return this.chance(p) ? make() : undefined
  }
  number(): number | null {
    return this.chance(0.06)
      ? null
      : this.chance(0.15)
        ? -this.whole(1, 400)
        : this.whole(0, 4_000) / this.one([1, 10, 8])
  }
  numbers(count: number): (number | null)[] {
    const list = Array.from({ length: count }, () => this.number())
    list[0] ??= 5
    return list
  }
}

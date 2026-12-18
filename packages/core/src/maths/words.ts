export class Words {
  readonly #number = new Float64Array(1)
  readonly #words = new Int32Array(this.#number.buffer)
  high(x: number): number { this.#number[0] = x; return this.#words[1] ?? 0 }
  low(x: number): number { this.#number[0] = x; return this.#words[0] ?? 0 }
  withHigh(x: number, high: number): number { this.#number[0] = x; this.#words[1] = high; return this.#number[0] }
  withoutLow(x: number): number { this.#number[0] = x; this.#words[0] = 0; return this.#number[0] }
  scaled(x: number, by: number): number {
    const power = (n: number): number => this.withHigh(0, (n + 1023) << 20)
    if (by > 1023) return by > 2046 ? x * power(1023) * power(1023) * power(Math.min(by - 2046, 1023)) : x * power(1023) * power(by - 1023)
    return by < -1022 ? x * power(-1022 + 54) * power(Math.max(by + 1022, -1022)) * power(-54) : x * power(by)
  }
}

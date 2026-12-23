export class NumberWriter {
  #bytes = new Uint8Array(1 << 16)
  #view = new DataView(this.#bytes.buffer)
  #at = 0
  #room(more: number): void {
    if (this.#at + more <= this.#bytes.length) return
    const next = new Uint8Array(Math.max(this.#bytes.length * 2, this.#at + more))
    next.set(this.#bytes)
    this.#bytes = next
    this.#view = new DataView(next.buffer)
  }
  readonly byte = (n: number): void => {
    this.#room(1)
    this.#bytes[this.#at++] = n
  }
  readonly count = (n: number): void => {
    this.#room(8)
    let left = n
    while (left >= 128) {
      this.#bytes[this.#at++] = (left % 128) + 128
      left = Math.floor(left / 128)
    }
    this.#bytes[this.#at++] = left
  }
  readonly step = (n: number): void => {
    this.count(n < 0 ? -n * 2 - 1 : n * 2)
  }
  readonly real = (n: number): void => {
    this.#room(8)
    this.#view.setFloat64(this.#at, n, true)
    this.#at += 8
  }
  readonly bytes = (): Uint8Array => this.#bytes.slice(0, this.#at)
}
export class NumberReader {
  readonly #bytes: Uint8Array
  readonly #view: DataView
  #at = 0
  constructor(bytes: Uint8Array) {
    this.#bytes = bytes
    this.#view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength)
  }
  get hasMore(): boolean {
    return this.#at < this.#bytes.length
  }
  readonly byte = (): number => {
    const n = this.#bytes[this.#at]
    if (n === undefined) throw new Error('This snapshot ends too early')
    this.#at++
    return n
  }
  readonly count = (): number => {
    let n = 0,
      scale = 1
    for (;;) {
      const b = this.byte()
      if (b < 128) return n + b * scale
      n += (b - 128) * scale
      scale *= 128
    }
  }
  readonly step = (): number => {
    const n = this.count()
    return n % 2 === 1 ? -(n + 1) / 2 : n / 2
  }
  readonly real = (): number => {
    const n = this.#view.getFloat64(this.#at, true)
    this.#at += 8
    return n
  }
}

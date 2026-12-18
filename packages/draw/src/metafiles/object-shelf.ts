import type { GdiObject } from './gdi-objects.ts'

const most = 20_000
export class ObjectShelf {
  readonly #objects = new Map<number, GdiObject>()
  #free = 0
  readonly get = (number: number): GdiObject | undefined => this.#objects.get(number)
  readonly put = (number: number, object: GdiObject): void => { if (this.#objects.size < most) this.#objects.set(number, object) }
  readonly drop = (number: number): void => { this.#objects.delete(number); this.#free = Math.min(this.#free, number) }
  readonly putInFirstGap = (object: GdiObject): void => {
    while (this.#objects.has(this.#free)) this.#free++
    this.put(this.#free, object)
  }
}

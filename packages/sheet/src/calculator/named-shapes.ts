import type { Spot } from './cell-node.ts'
import type { Mention } from './mentions.ts'
import type { Names } from './names.ts'

export interface NamedShape {
  readonly mentions: readonly Mention[]
  readonly at: Spot
  readonly meaning: string
}
export class NamedShapes {
  readonly #known = new Map<number, NamedShape>()
  readonly #gone = new Set<number>()
  #changed: readonly number[] = []
  readonly keep = (number: number, named: NamedShape): void => void this.#known.set(number, named)
  readonly isGone = (number: number): boolean => this.#gone.has(number)
  get changed(): readonly number[] {
    return this.#changed
  }
  readonly compare = (names: Names): void => {
    this.#changed = [...this.#known].flatMap(([number, { mentions, at, meaning }]) =>
      names.meaning(mentions, at) === meaning ? [] : [number],
    )
    for (const number of this.#changed) {
      this.#known.delete(number)
      this.#gone.add(number)
    }
  }
}

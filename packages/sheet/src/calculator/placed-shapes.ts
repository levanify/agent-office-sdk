import type { FormulaShape } from '../model/formula-shape.ts'
import type { Spot } from './cell-node.ts'
import type { ShiftedReferences } from './shifted-references.ts'

export interface PlacedShape {
  readonly number: number
  readonly isWhole: boolean
}
interface Variant {
  readonly references: readonly number[]
  readonly placed: PlacedShape
}
class Variants {
  readonly #all = new Map<string, Variant>()
  #last: Variant | undefined
  readonly find = (references: readonly number[]): PlacedShape | undefined => {
    if (this.#last !== undefined && isSame(references, this.#last.references)) return this.#last.placed
    const found = this.#all.get(references.join(' '))
    if (found !== undefined) this.#last = found
    return found?.placed
  }
  readonly keep = (references: readonly number[], placed: PlacedShape): void => {
    this.#last = { references, placed }
    this.#all.set(references.join(' '), this.#last)
  }
}
export class PlacedShapes {
  readonly #shifted: ShiftedReferences | undefined
  readonly #still = new Map<FormulaShape, PlacedShape>()
  readonly #moving = new Map<FormulaShape, Variants>()
  constructor(shifted: ShiftedReferences | undefined) {
    this.#shifted = shifted
  }
  readonly find = (shape: FormulaShape, at: Spot): PlacedShape | undefined =>
    this.#shifted === undefined ? this.#still.get(shape) : this.#moving.get(shape)?.find(this.#shifted.of(shape, at))
  readonly keep = (shape: FormulaShape, at: Spot, placed: PlacedShape): void => {
    if (this.#shifted === undefined) {
      this.#still.set(shape, placed)
      return
    }
    const known = this.#moving.get(shape) ?? new Variants()
    this.#moving.set(shape, known)
    known.keep(this.#shifted.of(shape, at), placed)
  }
}
const isSame = (a: readonly number[], b: readonly number[]): boolean =>
  a.length === b.length && a.every((n, i) => n === b[i])

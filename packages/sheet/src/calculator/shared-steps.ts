import type { Desk } from '../values/desk.ts'
import { Block, isFailure } from '../values/value.ts'
import type { Scalar } from '../model/cell.ts'

const fewestCells = 256,
  mostKept = 1_000_000,
  mostSeen = 20_000

export interface Bench extends Desk {
  readonly steps: SharedSteps
}
const sizeOf = ({ filled }: Block): number => filled.values.length
function scalarKey(value: Scalar): string | undefined {
  return isFailure(value) ? undefined : `${typeof value}:${String(value)}`
}
export class SharedSteps {
  readonly #numbers = new WeakMap<Block, number>()
  #last = 0
  #seen = new Set<string>()
  #kept = new Map<string, Block>()
  #before = new Map<string, Block>()
  #cells = 0
  clear(): void {
    this.#seen.clear()
    this.#kept.clear()
    this.#before.clear()
    this.#cells = 0
  }
  of(desk: Desk, by: string, inputs: readonly (Block | Scalar)[], make: () => Block): Block {
    const key = this.#key(by, inputs)
    if (key === undefined) return make()
    const known = this.#kept.get(key) ?? this.#before.get(key)
    if (known !== undefined) {
      desk.spend(1)
      this.#keep(key, known)
      return known
    }
    const made = make()
    if (this.#seen.has(key)) this.#keep(key, made)
    else {
      if (this.#seen.size >= mostSeen) this.#seen = new Set()
      this.#seen.add(key)
    }
    return made
  }
  #key(by: string, inputs: readonly (Block | Scalar)[]): string | undefined {
    let key = by,
      isLong = false
    for (const input of inputs) {
      const part = input instanceof Block ? this.#blockKey(input) : scalarKey(input)
      if (part === undefined) return undefined
      if (input instanceof Block && sizeOf(input) >= fewestCells) isLong = true
      key += `|${part}`
    }
    return isLong ? key : undefined
  }
  #blockKey(block: Block): string | undefined {
    if (block.rows === 1 && block.columns === 1) return scalarKey(block.at(0, 0))
    const known = this.#numbers.get(block)
    if (known !== undefined) return `#${known}`
    return block.source === undefined ? undefined : `#${this.#number(block)}`
  }
  #number(block: Block): number {
    this.#last++
    this.#numbers.set(block, this.#last)
    return this.#last
  }
  #keep(key: string, block: Block): void {
    if (this.#kept.has(key)) return
    if (!this.#numbers.has(block)) this.#number(block)
    if (this.#cells + sizeOf(block) > mostKept) {
      this.#before = this.#kept
      this.#kept = new Map()
      this.#cells = 0
    }
    this.#cells += sizeOf(block)
    this.#kept.set(key, block)
  }
}

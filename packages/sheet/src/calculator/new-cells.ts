import type { Block } from '../values/value.ts'
import type { CellNode } from './cell-node.ts'

const mostNewCells = 500_000,
  eachNewCell = 8
export class NewCells {
  readonly #made = new Map<CellNode, number>()
  #all = 0
  clear(): void {
    this.#made.clear()
    this.#all = 0
  }
  fits(owner: CellNode, { rows, columns }: Block, spend: (work: number) => void, asleep: number): boolean {
    const more = Math.max(
        0,
        rows * columns - 1 - (asleep > 0 ? asleep : owner.users.filter((user) => user.owner === owner).length),
      ),
      before = this.#made.get(owner) ?? 0
    if (more > before) spend((more - before) * eachNewCell)
    this.#made.set(owner, more)
    this.#all += more - before
    return this.#all <= mostNewCells
  }
}

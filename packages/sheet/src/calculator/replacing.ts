import type { CellNode } from './cell-node.ts'
import type { PlacedCell } from './moved-results.ts'
import type { Workings } from './workings.ts'

export class Replacing {
  #behind: readonly PlacedCell[] = []
  readonly #hadSlept = new Set<CellNode>()
  readonly #workings: () => Workings
  constructor(workings: () => Workings) {
    this.#workings = workings
  }
  get isBehind(): boolean {
    return this.#behind.length > 0
  }
  readonly forget = (): void => {
    this.#behind = []
  }
  readonly fallBehind = (cells: readonly PlacedCell[]): void => {
    this.#behind = [...this.#behind, ...cells]
    this.#wake(this.#behind)
  }
  readonly quietly = (): Set<CellNode> => {
    const behind = this.#behind
    this.#behind = []
    return this.seeds(behind)
  }
  readonly changedMeanwhile = (now: readonly PlacedCell[]): readonly CellNode[] => {
    if (this.#behind.length === 0) return []
    const { cells } = this.#workings(),
      touched = new Set(now.map((cell) => cells.placed(cell)))
    return this.#behind.flatMap((cell) => cells.placed(cell) ?? []).filter((node) => touched.has(node))
  }
  #wake(cells: readonly PlacedCell[]): void {
    const { cells: all } = this.#workings()
    if (all.rust === undefined) return
    for (const cell of cells.filter(all.isAsleep)) {
      const node = all.placed(cell)
      if (node !== undefined) this.#hadSlept.add(node)
    }
  }
  readonly seeds = (cells: readonly PlacedCell[]): Set<CellNode> => {
    this.#wake(cells)
    const { cells: all, spills } = this.#workings(),
      seeds = new Set<CellNode>()
    for (const { sheet, row, column } of cells) {
      const node = all.keyed(sheet, row, column, true)
      if (node === undefined) continue
      const { changed, freed } = this.#workings().replace(node, this.#hadSlept.delete(node))
      for (const follower of freed) for (const near of [follower, ...spills.needing(follower)]) seeds.add(near)
      if (!changed) continue
      seeds.add(node)
      for (const owner of spills.needing(node)) seeds.add(owner)
    }
    return seeds
  }
}

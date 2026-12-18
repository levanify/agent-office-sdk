import type { Range } from '../values/value.ts'
import type { CellNode } from './cell-node.ts'
import type { Cells } from './cells.ts'
import type { Names, Reach } from './names.ts'

export class Standing {
  readonly #cells: Cells
  readonly #reached = new Map<CellNode, Reach>()
  readonly #tried = new Map<CellNode, readonly Range[]>()
  constructor(cells: Cells) { this.#cells = cells }
  get mentioning(): Iterable<CellNode> { return this.#reached.keys() }
  readonly reachOf = (node: CellNode): Reach | undefined => this.#reached.get(node)
  readonly triedBy = (table: CellNode): readonly Range[] | undefined => this.#tried.get(table)
  readonly link = (node: CellNode, names: Names): void => {
    const pattern = node.program?.pattern
    if (pattern === undefined || pattern.mentions.length === 0 && !pattern.pointsElsewhere) return
    const reach = names.reach(pattern, node.at)
    this.#reached.set(node, reach)
    this.#watch(node, reach.ranges)
  }
  readonly unlink = (node: CellNode): void => {
    this.#leave(node, [...(this.#reached.get(node)?.ranges ?? []), ...(this.#tried.get(node) ?? [])])
    this.#reached.delete(node)
    this.#tried.delete(node)
  }
  readonly tried = (table: CellNode, ranges: readonly Range[]): void => {
    this.#leave(table, this.#tried.get(table) ?? [])
    this.#tried.set(table, ranges)
    this.#watch(table, ranges)
  }
  #watch(node: CellNode, ranges: readonly Range[]): void { for (const range of ranges) this.#cells.watched(range.sheet)?.watch(range).add(node) }
  #leave(node: CellNode, ranges: readonly Range[]): void { for (const range of ranges) this.#cells.watched(range.sheet)?.watch(range).remove(node) }
}

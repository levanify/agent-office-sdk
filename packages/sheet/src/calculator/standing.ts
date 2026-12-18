import type { Range } from '../values/value.ts'
import type { CellNode } from './cell-node.ts'
import type { Cells } from './cells.ts'
import type { Names, Reach } from './names.ts'
import type { Ripple } from './ripple.ts'
import { inputsAt, isWorkable, planOf, reachedFrom } from './table-plan.ts'

export class Standing {
  readonly #cells: Cells
  readonly #ripple: Ripple
  readonly #reached = new Map<CellNode, Reach>()
  readonly #tried = new Map<CellNode, readonly Range[]>()
  readonly #tables = new Set<CellNode>()
  readonly #moving = new Set<CellNode>()
  #relinked = new Set<CellNode>()
  readonly #wandering = new Map<CellNode, boolean>()
  constructor(cells: Cells, ripple: Ripple) { this.#cells = cells; this.#ripple = ripple }
  get mentioning(): Iterable<CellNode> { return this.#reached.keys() }
  readonly reachOf = (node: CellNode): Reach | undefined => this.#reached.get(node)
  readonly triedBy = (table: CellNode): readonly Range[] => this.#tried.get(table) ?? []
  get tableCount(): number { return this.#tables.size }
  readonly unsureNow = (): readonly CellNode[] => {
    const relinked = this.#relinked
    this.#relinked = new Set()
    if (relinked.size > 0 && this.#moving.size > 0) this.#forgetAbout(relinked)
    return [...this.#tables].filter(this.mayReadMore)
  }
  #forgetAbout(relinked: ReadonlySet<CellNode>): void {
    const known = new Map<string, boolean>()
    for (const table of this.#tables) {
      const inputs = inputsAt(this.#cells, table), key = inputs.map((n) => n.name).join(), meets = known.get(key) ?? reachedFrom(this.#ripple, inputs).some((n) => relinked.has(n))
      known.set(key, meets)
      if (!meets) continue
      this.#wandering.delete(table)
      this.#leave(table, this.triedBy(table))
      this.#tried.delete(table)
    }
  }
  readonly mayReadMore = (table: CellNode): boolean => {
    if (this.#tried.has(table)) return false
    const known = this.#wandering.get(table) ?? this.#wanders(table)
    this.#wandering.set(table, known)
    return known
  }
  readonly link = (node: CellNode, names: Names): void => {
    const pattern = node.program?.pattern
    this.#relinked.add(node)
    if (node.kind === 'data table') this.#tables.add(node)
    if (node.kind === 'spilling') this.#moving.add(node)
    if (pattern === undefined || pattern.mentions.length === 0 && !pattern.pointsElsewhere) return
    const reach = names.reach(pattern, node.at)
    this.#reached.set(node, reach)
    if (reach.wanders) this.#moving.add(node)
    this.#watch(node, reach.ranges)
  }
  readonly unlink = (node: CellNode): void => {
    this.#leave(node, [...(this.#reached.get(node)?.ranges ?? []), ...this.triedBy(node)])
    this.#tables.delete(node)
    this.#moving.delete(node)
    this.#relinked.delete(node)
    this.#reached.delete(node)
    this.#tried.delete(node)
  }
  readonly tried = (table: CellNode, ranges: readonly Range[]): void => {
    this.#leave(table, this.triedBy(table))
    this.#tried.set(table, ranges)
    this.#watch(table, ranges)
  }
  #wanders(table: CellNode): boolean {
    const plan = this.#moving.size === 0 ? undefined : planOf(this.#cells, this.#ripple, table)
    return plan !== undefined && isWorkable(plan) && plan.reached.some((n) => this.#moving.has(n))
  }
  #watch(node: CellNode, ranges: readonly Range[]): void { for (const range of ranges) this.#cells.watched(range.sheet)?.watch(range).add(node) }
  #leave(node: CellNode, ranges: readonly Range[]): void { for (const range of ranges) this.#cells.watched(range.sheet)?.watch(range).remove(node) }
}

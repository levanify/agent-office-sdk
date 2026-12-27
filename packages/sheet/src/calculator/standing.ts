import type { BesideCells } from '../model/beside-cells.ts'
import type { Range } from '../values/value.ts'
import type { CellNode } from './cell-node.ts'
import type { Cells } from './cells.ts'
import type { Names, Reach } from './names.ts'
import type { Ripple } from './ripple.ts'
import { inputsAt, planOf, reachedFrom, tableEdges } from './table-plan.ts'

export interface Tried {
  readonly ranges: readonly Range[]
  readonly asked: ReadonlySet<BesideCells>
}
export const untold = (): Tried => ({ ranges: [], asked: new Set() })
export class Standing {
  readonly #cells: Cells
  readonly #ripple: Ripple
  readonly #reached = new Map<CellNode, Reach>()
  readonly #tried = new Map<CellNode, Tried>()
  readonly #asking = new Map<BesideCells, Set<CellNode>>()
  readonly #tables = new Map<CellNode, readonly Range[]>()
  readonly #moving = new Set<CellNode>()
  #links = 0
  #relinked = new Map<CellNode, number>()
  readonly #knownAt = new Map<CellNode, number>()
  readonly #wandering = new Map<CellNode, boolean>()
  constructor(cells: Cells, ripple: Ripple) {
    this.#cells = cells
    this.#ripple = ripple
  }
  get mentioning(): Iterable<CellNode> {
    return this.#reached.keys()
  }
  readonly meansOther = (node: CellNode, names: Names): boolean => {
    const reach = this.#reached.get(node),
      pattern = node.program?.pattern
    return (
      reach === undefined ||
      pattern === undefined ||
      reach.readsNames ||
      names.reach(pattern, node.at).text !== reach.text
    )
  }
  readonly reachOf = (node: CellNode): Reach | undefined => this.#reached.get(node)
  readonly triedBy = (table: CellNode): readonly Range[] => this.#tried.get(table)?.ranges ?? []
  readonly asking = (kind: BesideCells): readonly CellNode[] => {
    const tried = [...this.#tried].filter(([, { asked }]) => asked.has(kind)).map(([table]) => table),
      mayAsk = this.#tried.size === this.#tables.size ? [] : (this.#asking.get(kind) ?? [])
    return [...tried, ...mayAsk]
  }
  readonly declared = (node: CellNode): readonly BesideCells[] =>
    this.#reached.get(node)?.asks ?? node.program?.pattern?.asks ?? []
  readonly askedInTrials = (kind: BesideCells): boolean =>
    [...this.#tried.values()].some(({ asked }) => asked.has(kind))
  get tableCount(): number {
    return this.#tables.size
  }
  readonly unsureNow = (): readonly CellNode[] => {
    const relinked = this.#relinked
    this.#relinked = new Map()
    if (relinked.size > 0 && this.#moving.size > 0) this.#forgetAbout(relinked)
    return [...this.#tables.keys()].filter(this.mayReadMore)
  }
  #forgetAbout(relinked: ReadonlyMap<CellNode, number>): void {
    const known = new Map<string, boolean>()
    for (const table of this.#tables.keys()) {
      const since = this.#knownAt.get(table)
      if (since === undefined || since === this.#links) continue
      const inputs = inputsAt(this.#cells, table),
        key = `${since} ${inputs.map((n) => n.name).join()}`,
        meets = known.get(key) ?? reachedFrom(this.#ripple, inputs).some((n) => (relinked.get(n) ?? 0) > since)
      known.set(key, meets)
      if (!meets) continue
      this.#wandering.delete(table)
      this.#knownAt.delete(table)
      this.#leave(table, this.triedBy(table))
      this.#tried.delete(table)
    }
  }
  readonly mayReadMore = (table: CellNode): boolean => {
    if (this.#tried.has(table)) return false
    const known = this.#wandering.get(table)
    if (known !== undefined) return known
    const wanders = this.#wanders(table)
    this.#wandering.set(table, wanders)
    this.#knownAt.set(table, this.#links)
    return wanders
  }
  readonly link = (node: CellNode, names: Names): void => {
    const pattern = node.program?.pattern
    this.#relinked.set(node, ++this.#links)
    if (node.kind === 'data table') {
      const edges = tableEdges(this.#cells, node)
      this.#tables.set(node, edges)
      this.#watch(node, edges)
    }
    if (node.kind === 'spilling') this.#moving.add(node)
    for (const kind of pattern?.asks ?? []) this.#mayAsk(kind, node)
    if (pattern === undefined || (pattern.mentions.length === 0 && !pattern.pointsElsewhere)) return
    const reach = names.reach(pattern, node.at)
    this.#reached.set(node, reach)
    for (const kind of reach.asks) this.#mayAsk(kind, node)
    if (reach.wanders) this.#moving.add(node)
    this.#watch(node, reach.ranges)
  }
  readonly woken = (node: CellNode, names: Names): void => {
    const pattern = node.program?.pattern
    if (node.kind === 'spilling') this.#moving.add(node)
    if (pattern === undefined || pattern.mentions.length === 0) return
    const reach = names.reach(pattern, node.at)
    this.#reached.set(node, reach)
    if (reach.wanders) this.#moving.add(node)
    this.#watch(node, reach.ranges)
  }
  readonly unlink = (node: CellNode): void => {
    this.#leave(node, [
      ...(this.#reached.get(node)?.ranges ?? []),
      ...this.triedBy(node),
      ...(this.#tables.get(node) ?? []),
    ])
    for (const nodes of this.#asking.values()) nodes.delete(node)
    this.#tables.delete(node)
    this.#moving.delete(node)
    this.#relinked.delete(node)
    this.#reached.delete(node)
    this.#tried.delete(node)
    this.#knownAt.delete(node)
  }
  readonly tried = (table: CellNode, tried: Tried): void => {
    this.#leave(table, this.triedBy(table))
    this.#tried.set(table, tried)
    this.#wandering.delete(table)
    this.#knownAt.set(table, this.#links)
    this.#watch(table, tried.ranges)
  }
  #mayAsk(kind: BesideCells, node: CellNode): void {
    const known = this.#asking.get(kind)
    if (known === undefined) this.#asking.set(kind, new Set([node]))
    else known.add(node)
  }
  #wanders(table: CellNode): boolean {
    const mayMove = this.#moving.size > 0 || this.#cells.rust?.mayHaveLists === true,
      plan = !mayMove ? undefined : planOf(this.#cells, this.#ripple, table)
    return plan !== undefined && plan.reached.some((n) => this.#moving.has(n))
  }
  #watch(node: CellNode, ranges: readonly Range[]): void {
    for (const range of ranges) this.#cells.watched(range.sheet)?.watch(range).add(node)
  }
  #leave(node: CellNode, ranges: readonly Range[]): void {
    for (const range of ranges) this.#cells.watched(range.sheet)?.watch(range).remove(node)
  }
}

import type { Scalar } from '../model/cell.ts'
import type { Calculation } from '../model/workbook.ts'
import type { CellNode } from './cell-node.ts'
import type { Evaluation } from './evaluation.ts'
import type { RustCells } from './rust-cells.ts'
import { RustChange } from './rust-change.ts'
import type { Workings } from './workings.ts'

const mostBehind = 10_000
type Kept = Pick<CellNode, 'kind' | 'state' | 'value'>
export interface Trying {
  readonly rust: RustCells
  readonly workings: Workings
  readonly evaluation: Evaluation
  readonly settings: Calculation
  readonly most: number | undefined
}
export class RustTrials {
  readonly #trying: Trying
  readonly #inputs: readonly CellNode[]
  readonly #results: readonly CellNode[]
  readonly #kept: Map<CellNode, Kept>
  readonly #asked = new Set<CellNode>()
  #change: RustChange | undefined
  constructor(trying: Trying, inputs: readonly CellNode[], results: readonly CellNode[]) {
    this.#trying = trying
    this.#inputs = inputs
    this.#results = results
    this.#kept = new Map([...inputs, ...results].map((node) => [node, pick(node)]))
  }
  get #wanted(): readonly CellNode[] {
    const { rust, workings } = this.#trying
    return [...[...workings.spills.owners].filter((owner) => rust.isWaiting(owner)), ...this.#results]
  }
  readonly attempt = (values: readonly Scalar[]): readonly CellNode[] | undefined => {
    const { rust, workings, evaluation, settings, most } = this.#trying
    this.#undo(false)
    const change = new RustChange(rust, workings, evaluation, { wanted: () => this.#wanted, most })
    this.#change = change
    change.begin(settings)
    rust.onlyWanted()
    for (const [i, node] of this.#inputs.entries()) {
      node.kind = 'typed'
      node.state = 'none'
      node.value = values[i] ?? null
      rust.adopt(node, undefined, node.value)
    }
    if (!change.works() || this.#meetsTables(change)) return undefined
    for (const node of change.left) this.#asked.add(node)
    for (const node of this.#results) {
      if (!node.calculates || !rust.wasReached(node)) continue
      node.value = rust.peek(node.sheet, node.row, node.column)
      node.state = 'calculated'
    }
    return change.left
  }
  readonly reaches = (node: CellNode): boolean => this.#trying.rust.wasReached(node)
  readonly end = (): void => {
    const { rust, workings, evaluation, settings } = this.#trying
    for (const node of this.#change?.left ?? []) this.#asked.add(node)
    this.#undo(true)
    if (this.#asked.size === 0) return
    const again = new RustChange(rust, workings, evaluation)
    again.begin(settings)
    for (const node of this.#asked) rust.touch(node)
    again.works()
    again.undo()
  }
  #isApart: boolean | undefined
  #meetsTables({ tables }: RustChange): boolean {
    this.#isApart ??= this.#standsApart(tables)
    return !this.#isApart
  }
  #standsApart(tables: ReadonlySet<CellNode>): boolean {
    const cells = [...tables].flatMap((owner) => [owner, ...owner.users.filter((node) => node.owner === owner)]),
      behind = this.#trying.workings.ripple.within(cells, cells.length + mostBehind),
      results = new Set(this.#results)
    return behind?.some((node) => results.has(node)) === false
  }
  #undo(refresh: boolean): void {
    const change = this.#change
    this.#change = undefined
    if (change === undefined) return
    change.undo(refresh)
    for (const [node, { kind, state, value }] of this.#kept) {
      node.kind = kind
      node.state = state
      node.value = value
    }
  }
}
const pick = ({ kind, state, value }: CellNode): Kept => ({ kind, state, value })

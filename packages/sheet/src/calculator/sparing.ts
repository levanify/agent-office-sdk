import type { Block } from '../values/value.ts'
import { sameScalar } from './agreeing.ts'
import { steps, type CellNode } from './cell-node.ts'
import type { Ripple } from './ripple.ts'

interface Known extends Pick<CellNode, 'value' | 'usable' | 'relies'> {
  readonly list: Block | undefined
}
interface Ways {
  readonly listOf: (node: CellNode) => Block | undefined
  readonly work: (node: CellNode) => void
}
const mostPasses = 4,
  besideOwner = 0.5,
  ranksApart = 2_097_152

const holdsList = (node: CellNode): boolean => node.kind === 'spilling' || node.kind === 'block'
function sameList(now: Block | undefined, was: Block | undefined): boolean {
  if (now === was) return true
  if (now?.rows !== was?.rows || now?.columns !== was?.columns) return false
  const before = was?.values ?? []
  return now?.values.every((value, i) => sameScalar(value, before[i] ?? null)) !== false
}
export class Sparing {
  readonly #ways: Ways
  #ripple: Ripple | undefined
  #spread: ((node: CellNode) => void) | undefined
  #known = new Map<CellNode, Known>()
  #late = new Set<CellNode>()
  #edited: ReadonlySet<CellNode> = new Set()
  #rank = 0
  #resting = false
  constructor(ways: Ways) {
    this.#ways = ways
  }
  sitAt(ripple: Ripple | undefined): void {
    this.#ripple = ripple
  }
  readonly ranksFrom = (rank: number): void => {
    this.#rank = Math.max(this.#rank, rank)
  }
  begin(trying: boolean): void {
    this.#resting = trying
  }
  readonly entered = (node: CellNode): void => {
    if (this.#spread === undefined) return
    node.needed = false
    if (this.#edited.has(node)) return
    this.#known.set(node, {
      value: node.value,
      usable: node.usable,
      relies: node.relies,
      list: holdsList(node) ? this.#ways.listOf(node) : undefined,
    })
  }
  readonly read = (node: CellNode, user: CellNode): void => {
    if (this.#spread !== undefined && user.rank > 0 && node.rank > user.rank) user.rank = 0
  }
  readonly done = (nodes: readonly CellNode[]): void => {
    if (this.#resting) return
    this.#place(nodes)
    if (this.#spread === undefined) return
    for (const node of nodes) if (this.#moved(node)) this.#spread(node)
  }
  #place(nodes: readonly CellNode[]): void {
    const [first] = nodes
    if (nodes.length === 1 && first?.kind === 'shown' && first.owner !== undefined) {
      first.rank = first.owner.rank + besideOwner
      return
    }
    const rank = first?.rank ?? 0
    if (this.#spread !== undefined && rank > 0 && nodes.every((node) => node.rank === rank)) return
    this.#rank++
    for (const node of nodes) node.rank = this.#rank
  }
  #moved(node: CellNode): boolean {
    const known = this.#known.get(node)
    return (
      known === undefined ||
      known.usable !== node.usable ||
      known.relies !== node.relies ||
      !sameScalar(known.value, node.value) ||
      (holdsList(node) && !sameList(this.#ways.listOf(node), known.list))
    )
  }
  #sameIn(owner: CellNode): (follower: CellNode) => boolean {
    const known = this.#known.get(owner),
      now = this.#ways.listOf(owner),
      was = known?.list
    if (
      owner.kind !== 'spilling' ||
      now === undefined ||
      was === undefined ||
      now.rows !== was.rows ||
      now.columns !== was.columns ||
      known?.usable !== owner.usable ||
      known.relies !== owner.relies
    )
      return () => false
    return ({ kind, row, column }) =>
      kind === 'shown' &&
      sameScalar(now.at(row - owner.row, column - owner.column), was.at(row - owner.row, column - owner.column))
  }
  run(nodes: readonly CellNode[], seeds: Iterable<CellNode>): boolean {
    const ripple = this.#ripple
    if (ripple === undefined || this.#resting) return false
    let waiting = nodes,
      moved = seeds
    this.#edited = new Set(seeds)
    try {
      for (let pass = 0; pass < mostPasses; pass++) {
        this.#pass(ripple, waiting, moved)
        if (this.#late.size === 0) return true
        moved = this.#late
        this.#edited = new Set()
        const next: CellNode[] = []
        ripple.from(moved, (node) => {
          if (!node.calculates) return
          node.step = steps.waiting
          next.push(node)
        })
        waiting = next
      }
    } finally {
      this.#spread = undefined
      this.#edited = new Set()
      this.#known = new Map()
      this.#late = new Set()
    }
    for (const node of nodes) node.step = steps.waiting
    return false
  }
  #pass(ripple: Ripple, nodes: readonly CellNode[], seeds: Iterable<CellNode>): void {
    this.#known = new Map()
    this.#late = new Set()
    for (const node of nodes) node.needed = node.skipped = false
    const next = ripple.spreading()
    const tell = (user: CellNode): void => {
      if (user.step === steps.waiting) user.needed = true
      else if (user.skipped) this.#late.add(user)
    }
    this.#spread = (node) => {
      const isSame = this.#sameIn(node)
      next(node, (user) => {
        if (user.owner !== node || !isSame(user)) tell(user)
      })
    }
    for (const seed of seeds)
      if (seed.calculates) seed.needed = true
      else this.#spread(seed)
    const order = this.#ordered(nodes)
    for (let from = 0; from < order.length;) {
      const rank = order[from]?.rank ?? 0
      let to = from + 1
      while (rank > 0 && Number.isInteger(rank) && order[to]?.rank === rank) to++
      const together = order.slice(from, to)
      if (together.some(this.#isNeeded)) for (const node of together) this.#ways.work(node)
      else
        for (const node of together)
          if (node.step === steps.waiting) {
            node.step = steps.done
            node.skipped = true
          }
      from = to
    }
  }
  readonly #isNeeded = (node: CellNode): boolean =>
    node.needed || !node.usable || node.relies || node.kind === 'data table'
  #ordered(nodes: readonly CellNode[]): readonly CellNode[] {
    const places = Float64Array.from(nodes, (node, i) => node.rank * 2 * ranksApart + i).sort()
    return Array.from(places, (place) => nodes[place % ranksApart]).filter((node) => node !== undefined)
  }
}

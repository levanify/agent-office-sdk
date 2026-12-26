import type { Calculation } from '../model/workbook.ts'
import type { Block } from '../values/value.ts'
import { steps, type CellNode } from './cell-node.ts'
import { Closed, iterate, leaveLoop } from './iteration.ts'
import type { Before, SavedAnswers } from './saved-answers.ts'

interface Present {
  readonly before: ReadonlyMap<CellNode, Before>
  readonly settings: Calculation
  readonly quiet: boolean
  readonly opening: boolean
}
interface Ways {
  readonly present: () => Present
  readonly cache: SavedAnswers
  readonly listOf: (node: CellNode) => Block | undefined
  readonly again: (node: CellNode) => void
  readonly done: (nodes: readonly CellNode[]) => void
}
export class Circles {
  readonly loops = new Set<CellNode>()
  readonly #ways: Ways
  readonly #closed = new Closed()
  readonly #met: CellNode[] = []
  #inside = 0
  constructor(ways: Ways) {
    this.#ways = ways
  }
  clear(): void {
    this.loops.clear()
    this.#closed.clear()
  }
  readonly leaveLoops = (hasLeft: (node: CellNode) => boolean): void => {
    for (const node of this.loops) {
      if (!hasLeft(node)) continue
      this.loops.delete(node)
      node.iteration = undefined
    }
  }
  readonly backInLoops = (nodes: readonly CellNode[]): void => {
    for (const node of nodes) this.loops.add(node)
  }
  leave(): void {
    this.#closed.clear()
  }
  finish(node: CellNode): void {
    if (this.#inside > 0) this.#met.push(node)
    const members = this.#closed.circleOf(node)
    if (members !== undefined) this.#ways.done(this.#goRound(members))
    else if (node.step === steps.done) this.#ways.done([node])
  }
  #goRound(members: readonly CellNode[]): readonly CellNode[] {
    const { before, settings, quiet, opening } = this.#ways.present(),
      { cache, listOf, again } = this.#ways
    for (const m of members) this.loops.add(m)
    if (!settings.loops) {
      leaveLoop(members, before, cache, opening)
      return members
    }
    let taken = this.#met.length
    this.#inside++
    try {
      return iterate(members, {
        before,
        settings,
        quiet,
        listOf,
        note: (m) => {
          this.loops.add(m)
        },
        again,
        joining: () => {
          const met = this.#met.slice(taken)
          taken = this.#met.length
          return met
        },
      })
    } finally {
      this.#inside--
      if (this.#inside === 0) this.#met.length = 0
    }
  }
}
export const inLoop = ({ looped }: CellNode): boolean => looped

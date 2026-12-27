import type { Scalar } from '../model/cell.ts'
import { Block, Range, failures, type Value } from '../values/value.ts'
import { steps, type CellNode } from './cell-node.ts'
import type { Desktop } from './desktop.ts'
import type { KeptLists } from './kept-lists.ts'
import { NewCells } from './new-cells.ts'
import type { Before } from './saved-answers.ts'
import { shownIn } from './shown-cells.ts'
import type { Signals } from './signals.ts'

interface Ways {
  readonly signals: Signals
  readonly spend: (work: number) => void
  readonly blocks: Pick<KeptLists, 'get'>
  readonly keep: (node: CellNode, block: Block | undefined) => void
  readonly cramp: (node: CellNode, block: Block) => void
  readonly listless: ReadonlySet<CellNode>
  readonly desk: () => Desktop | undefined
  readonly offered: (node: CellNode) => Block | undefined
  readonly read: (node: CellNode) => Scalar
  readonly before: (node: CellNode) => Before
}
export class CellResults {
  readonly newCells = new NewCells()
  #given: ReadonlyMap<CellNode, Scalar> = new Map()
  #asleepBy: (node: CellNode) => number = () => 0
  readonly #ways: Ways
  constructor(ways: Ways) {
    this.#ways = ways
  }
  get given(): ReadonlyMap<CellNode, Scalar> {
    return this.#given
  }
  readonly give = (given: ReadonlyMap<CellNode, Scalar>): void => {
    this.#given = given
  }
  readonly asleepWith = (asleepBy: (node: CellNode) => number): void => {
    this.#asleepBy = asleepBy
  }
  of(node: CellNode): Scalar {
    const desk = this.#ways.desk(),
      { program, owner } = node
    if (desk === undefined) throw new Error('Nobody sits at the desk')
    if (node.kind === 'shown') {
      if (owner === undefined) return null
      const first = this.#ways.read(owner),
        block = this.#ways.blocks.get(owner)
      if (block === undefined && this.#ways.listless.has(owner)) throw this.#ways.signals.tooMuch
      if (block === undefined) {
        if (owner.step === steps.working) return this.#ways.before(node).value
        return owner.kind === 'block' ? first : null
      }
      return desk.precise(node, shownIn(block, node, owner))
    }
    const given = node.kind === 'data table' ? this.#given.get(node) : undefined
    if (given !== undefined) {
      node.relies = true
      return desk.precise(node, given)
    }
    if (program?.pattern === undefined) throw this.#ways.signals.onlyExcel
    const offered = node.kind === 'spilling' ? this.#ways.offered(node) : undefined
    if (offered !== undefined) return this.#keepBlock(node, offered, desk)
    const value = program.pattern.run({
      references: desk.programs.referencesFor(node, this.#ways.read),
      words: undefined,
    })
    if (node.kind === 'plain') return desk.precise(node, desk.one(value) ?? 0)
    return this.#keepBlock(node, value, desk)
  }
  #keepBlock(node: CellNode, value: Value, desk: Desktop): Scalar {
    if (!(value instanceof Block || (value instanceof Range && !value.single))) {
      this.#ways.keep(node, undefined)
      return desk.precise(node, desk.one(value) ?? 0)
    }
    const block = desk.block(value)
    if (node.kind === 'spilling' && !desk.hasRoom(node, block)) {
      this.#ways.keep(node, undefined)
      this.#ways.cramp(node, block)
      return failures.spill
    }
    if (node.kind === 'spilling' && !this.newCells.fits(node, block, this.#ways.spend, this.#asleepBy(node)))
      throw this.#ways.signals.tooMuch
    this.#ways.keep(node, block)
    return desk.precise(node, block.at(0, 0) ?? 0)
  }
}

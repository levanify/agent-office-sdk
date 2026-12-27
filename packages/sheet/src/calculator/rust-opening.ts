import { atOnce, neverOver, type IsOver, type Steps } from '@office/core'
import { shownValue, type Scalar } from '../model/cell.ts'
import type { CellNode } from './cell-node.ts'
import type { Calculation } from '../model/workbook.ts'
import type { Before, Evaluation } from './evaluation.ts'
import type { Answer, CellAt, ChangedCell } from './rust-answers.ts'
import type { RustCells } from './rust-cells.ts'
import { hasGrown } from './in-doubt.ts'
import { shownIn } from './shown-cells.ts'
import type { Workings } from './workings.ts'

export interface RanAgain {
  readonly left: readonly CellNode[]
  readonly changed: readonly ChangedCell[]
  readonly heads: readonly CellNode[]
  readonly later: ReadonlySet<CellNode>
}
export class RustOpening {
  readonly #rust: RustCells
  readonly #workings: Workings
  readonly #evaluation: Evaluation
  readonly #settings: Calculation
  readonly #leftOff: CellNode[] = []
  constructor(rust: RustCells, workings: Workings, evaluation: Evaluation, settings: Calculation) {
    this.#settings = settings
    this.#rust = rust
    this.#workings = workings
    this.#evaluation = evaluation
  }
  *run(isOver: IsOver): Steps<readonly CellNode[]> {
    this.#rust.calmLoops(this.#settings, true)
    const left = yield* this.#ran(isOver),
      { cells } = this.#workings
    for (const node of cells.wakeAll([...this.#rust.differing, ...cells.takeStale()]))
      this.#evaluation.recordBefore(node, this.#savedOf(node))
    for (const owner of this.#leftOff) {
      const size = this.#workings.spills.asleepBy(owner)
      if (size !== undefined) cells.leaveSaved(owner, size)
    }
    return left
  }
  readonly again = (quietLoops: boolean): RanAgain => {
    this.#rust.calmLoops(this.#settings, quietLoops)
    this.#rust.later.putOffLists(true)
    const left = atOnce(this.#ran(neverOver)),
      { cells } = this.#workings,
      rust = this.#rust,
      changed: ChangedCell[] = [],
      heads = cells.wakeAll(rust.putOff),
      later = new Set([...cells.all, ...this.#evaluation.before.keys()].filter(rust.later.has))
    for (const node of later) this.#takeBack(node)
    rust.later.putOffLists(false)
    for (const at of [...rust.differing, ...cells.takeStale()]) {
      const node = cells.awake(at)
      if (node === undefined) changed.push({ ...at, value: rust.peek(at.sheet, at.row, at.column) })
      else this.#evaluation.recordBefore(node, this.#savedOf(node))
    }
    return { left, changed, heads, later }
  };
  *#ran(isOver: IsOver): Steps<readonly CellNode[]> {
    const { cells } = this.#workings,
      rust = this.#rust,
      evaluation = this.#evaluation
    rust.listenTo({
      waits: () => {
        throw evaluation.signals.waiting
      },
      answer: this.#answer,
      goRound: this.#goRound,
      circleSolved: this.#circleSolved,
    })
    evaluation.partnerWith({
      look: (node) => {
        const value = rust.read(node.sheet, node.row, node.column)
        if (cells.isGuest(node)) node.value = value
        else if (node.kind === 'spilling' && rust.isSettled(node.sheet, node.row, node.column)) this.#follow(node)
      },
      tell: rust.tell,
      offered: rust.later.offered,
    })
    yield* rust.running(isOver)
    evaluation.partnerWith(undefined, rust.lastOrder)
    cells.afterRust(rust)
    for (const node of cells.all) if (node.kind === 'spilling') this.#follow(node)
    const left = cells.wakeAll(rust.unsure)
    for (const node of left) this.#takeBack(node)
    return left
  }
  #follow(node: CellNode): void {
    if (this.#evaluation.before.has(node)) return
    this.#evaluation.recordBefore(node, { ...this.#savedOf(node), relies: node.relies })
    node.value = this.#rust.peek(node.sheet, node.row, node.column)
    node.state = 'calculated'
  }
  #savedOf(node: CellNode): Before {
    const cell = this.#workings.cells.cellOf(node)
    return { state: cell?.result?.state ?? 'none', value: shownValue(cell), relies: false }
  }
  #takeBack(node: CellNode): void {
    const { state, value, relies } = this.#evaluation.before.get(node) ?? this.#savedOf(node)
    node.state = state
    node.value = value
    node.relies = relies
  }
  readonly #awake = (at: CellAt): CellNode | undefined => {
    const { cells } = this.#workings,
      node = cells.at(at.sheet, at.row, at.column)
    if (node !== undefined && cells.takeGuest(node)) this.#takeBack(node)
    return node
  }
  readonly #answer = (at: CellAt): Answer => {
    const node = this.#awake(at)
    if (node === undefined) return 'unsettled'
    const { later } = this.#rust,
      { reads } = later,
      answer = this.#evaluation.answer(node)
    if (answer !== 'waits' && later.reads > reads) return 'later'
    if (answer === 'settled' && later.isOn && hasGrown(node, this.#workings, this.#evaluation)) return 'grown'
    if (answer === 'settled') this.#tellBlock(node)
    return answer
  }
  #tellBlock(node: CellNode): boolean {
    if (node.kind === 'spilling') this.#rust.noteList(node, this.#workings.spills.settledSize(node))
    const size = this.#workings.spills.asleepBy(node)
    if (size === undefined) return false
    if (this.#evaluation.leftOff(node)) {
      this.#leftOff.push(node)
      return false
    }
    const block = this.#evaluation.blockOf(node),
      values: Scalar[] = []
    for (let r = 0; r < size.rows; r++)
      for (let c = 0; c < size.columns; c++)
        values.push(block === undefined ? null : shownIn(block, { row: node.row + r, column: node.column + c }, node))
    this.#rust.tellBlock(size, values)
    return true
  }
  readonly #circleSolved = (cells: readonly CellAt[], rounds: number, residual: number): void => {
    const report: NonNullable<CellNode['iteration']> = { state: 'converged', rounds, residual }
    for (const at of cells) {
      const node = this.#awake(at)
      if (node === undefined) continue
      this.#evaluation.recordBefore(node, this.#savedOf(node))
      node.value = this.#rust.peek(at.sheet, at.row, at.column)
      node.state = 'calculated'
      node.relies = false
      node.iteration = report
      this.#evaluation.backInLoops([node])
    }
  }
  readonly #goRound = (cells: readonly CellAt[]): boolean => {
    const members = cells.flatMap((at) => this.#awake(at) ?? [])
    for (const node of members) {
      this.#evaluation.recordBefore(node, this.#savedOf(node))
      this.#takeBack(node)
    }
    const { reads } = this.#rust.later
    if (this.#evaluation.solve(members) !== true || this.#rust.later.reads > reads) return false
    for (const node of members) this.#rust.give(node, node.value)
    for (const node of members) if (this.#tellBlock(node)) this.#rust.spread(node)
    return true
  }
}

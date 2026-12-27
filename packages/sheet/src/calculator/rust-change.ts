import type { Calculation } from '../model/workbook.ts'
import type { Scalar } from '../model/cell.ts'
import { addAll } from '../model/extremes.ts'
import { Range, type Block } from '../values/value.ts'
import { sameScalar } from './agreeing.ts'
import type { CellNode } from './cell-node.ts'
import type { Evaluation } from './evaluation.ts'
import type { Answer, CellAt } from './rust-answers.ts'
import type { RustCells } from './rust-cells.ts'
import { hasGrown } from './in-doubt.ts'
import { shownIn } from './shown-cells.ts'
import type { Keeping } from './spills.ts'
import type { Workings } from './workings.ts'

const mostCells = 5_000_000,
  mostRounds = 64,
  mostLinks = 400_000,
  mostResizes = 32
interface Link {
  readonly range: Range
  readonly users: Iterable<CellNode>
}
interface Limits {
  readonly wanted?: () => Iterable<CellNode>
  readonly most?: number | undefined
}
type Shown = Pick<CellNode, 'state' | 'value'>
export class RustChange {
  readonly #rust: RustCells
  readonly #workings: Workings
  readonly #evaluation: Evaluation
  readonly #most: number
  readonly #wanted: (() => Iterable<CellNode>) | undefined
  readonly tables = new Set<CellNode>()
  #isBeyond = false
  #lists: Keeping | undefined
  readonly #blocks = new Map<CellNode, Block | undefined>()
  readonly #looped = new Set<CellNode>()
  readonly #solved = new Set<CellNode>()
  readonly #answered = new Set<CellNode>()
  readonly #resized = new Set<CellNode>()
  readonly #moved = new Map<CellNode, Shown>()
  #round = 0
  #enough = 0
  constructor(rust: RustCells, workings: Workings, evaluation: Evaluation, { wanted, most }: Limits = {}) {
    this.#wanted = wanted
    this.#most = Math.min(most ?? mostCells, mostCells)
    this.#rust = rust
    this.#workings = workings
    this.#evaluation = evaluation
  }
  get left(): readonly CellNode[] {
    return [...this.#blocks.keys()]
  }
  get written(): readonly CellNode[] {
    return [...this.#solved, ...this.#resized]
  }
  readonly begin = (settings: Calculation): void => {
    this.#enough = settings.loopChange
    const { cells, reads, spills } = this.#workings
    cells.forgetLines()
    this.#rust.beginChange(settings)
    this.#evaluation.begin('editing', settings, false, false, true)
    reads.begin(new Set())
    this.#lists = spills.keep()
    this.#listen()
  }
  readonly keep = (): void => {
    this.#evaluation.leaveLoops((node) => !this.#solved.has(node) && this.#rust.wasReached(node))
    this.#end()
  }
  readonly undo = (refresh = true, seeds?: ReadonlySet<CellNode>): void => {
    const rust = this.#rust,
      stale = refresh
        ? this.#workings.cells.all.filter(
            (node) => node.calculates && seeds?.has(node) !== true && rust.wasReached(node),
          )
        : []
    this.#lists?.back()
    this.#putBack()
    rust.endChange(false)
    for (const node of stale) node.value = rust.peek(node.sheet, node.row, node.column)
    this.#end()
  }
  #end(): void {
    this.#lists?.end()
    this.#workings.spills.takeHanded()
    this.#evaluation.partnerWith(undefined)
    this.#workings.cells.forgetLines()
  }
  readonly works = (): boolean => {
    const rust = this.#rust
    for (; this.#round < mostResizes; this.#round++) {
      if (!this.#reaches()) return false
      for (const node of this.#wanted?.() ?? []) rust.want(node)
      if (!rust.changing(() => this.#isBeyond)) return false
      const moved = this.#settled()
      if (moved.length === 0) return rust.later.count === 0
      rust.nextRound()
      this.#workings.cells.forgetLines()
      for (const node of moved) {
        const { owner } = node
        this.#solved.add(node)
        if (node.calculates && (node.kind !== 'shown' || owner === undefined)) {
          rust.touch(node)
          continue
        }
        const list = owner === undefined ? undefined : this.#evaluation.blockOf(owner)
        if (owner !== undefined && list !== undefined) {
          node.value = shownIn(list, node, owner)
          node.state = 'calculated'
        }
        rust.adopt(node, owner, node.value)
      }
      for (const owner of this.#resized) rust.noteList(owner, this.#workings.spills.settledSize(owner))
    }
    return false
  }
  #settled(): readonly CellNode[] {
    const { spills } = this.#workings,
      moved = new Set<CellNode>()
    for (const owner of this.#answered) {
      if (this.#evaluation.crampedOf(owner) === undefined && spills.fits(owner)) continue
      for (const node of spills.followersOf(owner))
        if (!this.#moved.has(node)) this.#moved.set(node, { state: node.state, value: node.value })
      for (const node of spills.settle(owner)) moved.add(node)
    }
    this.#answered.clear()
    return [...moved]
  }
  #reaches(): boolean {
    let links = this.#links()
    if (links.length > mostLinks) return false
    for (let round = 0; round < mostRounds; round++) {
      if (!this.#rust.reach(this.#most)) return false
      const left: Link[] = [],
        count = links.length
      for (const link of links) {
        if (!this.#rust.isTouched(link.range)) {
          left.push(link)
          continue
        }
        for (const user of link.users) {
          if (user.kind === 'data table') this.tables.add(user.owner ?? user)
          if (!user.calculates || user.kind === 'data table') continue
          if (!user.usable) return false
          this.#rust.touchReader(user, link.range)
        }
      }
      if (left.length === count) return true
      links = left
    }
    return false
  }
  #links(): readonly Link[] {
    const { cells } = this.#workings,
      found: Link[] = []
    for (const node of cells.all) if (node.users.length > 0) found.push({ range: rangeOf(node), users: node.users })
    for (let sheet = 0; sheet < cells.count; sheet++) addAll(found, cells.watched(sheet)?.watching() ?? [])
    return found
  }
  #listen(): void {
    const rust = this.#rust,
      evaluation = this.#evaluation
    rust.listenTo({
      waits: () => {
        throw evaluation.signals.waiting
      },
      answer: this.#answer,
      goRound: this.#goRound,
      circleStands: this.#circleStands,
      circleSolved: this.#circleSolved,
    })
    evaluation.partnerWith({
      look: (node) => {
        const value = rust.read(node.sheet, node.row, node.column)
        if (rust.isSettled(node.sheet, node.row, node.column)) node.value = value
      },
      tell: rust.tell,
      offered: rust.later.offered,
    })
  }
  readonly #answer = (at: CellAt): Answer => {
    const node = this.#workings.cells.at(at.sheet, at.row, at.column)
    if (this.#isBeyond || node === undefined || node.kind === 'data table') return this.#leave()
    this.#remember(node)
    const { later } = this.#rust,
      { reads } = later,
      answer = this.#evaluation.answer(node)
    if (answer !== 'waits' && later.reads > reads) return 'later'
    if (answer === 'unsettled') return this.#leave()
    if (answer !== 'settled') return answer
    this.#tellBlock(node)
    return hasGrown(node, this.#workings, this.#evaluation) ? 'grown' : answer
  }
  readonly #goRound = (places: readonly CellAt[]): boolean | 'waits' => {
    const evaluation = this.#evaluation,
      members = places.flatMap((at) => this.#workings.cells.at(at.sheet, at.row, at.column) ?? [])
    if (this.#isBeyond || members.some(({ kind }) => kind === 'data table')) return this.#stop()
    for (const node of members) {
      this.#remember(node)
      const was = evaluation.before.get(node)
      if (was !== undefined) evaluation.putBack(node, was, this.#blocks.get(node))
      node.value = this.#rust.peek(node.sheet, node.row, node.column)
      evaluation.recordBefore(node, {
        state: node.state,
        value: node.value,
        relies: node.relies,
        iteration: node.iteration,
      })
    }
    this.#rust.hold(new Set(members))
    const { reads } = this.#rust.later,
      isSolved = evaluation.solve(members)
    this.#rust.hold(new Set())
    if (isSolved === 'waits') return 'waits'
    if (!isSolved || this.#rust.later.reads > reads) return this.#stop()
    for (const node of members) {
      this.#rust.give(node, node.value)
      this.#solved.add(node)
    }
    for (const node of members) {
      if (node.kind !== 'spilling') continue
      this.#tellBlock(node)
      this.#rust.spread(node)
    }
    return true
  }
  readonly #circleStands = (places: readonly CellAt[]): void => {
    for (const at of places) {
      const node = this.#workings.cells.awake(at)
      if (node === undefined) continue
      this.#remember(node)
      const was = this.#evaluation.before.get(node)
      if (was !== undefined) this.#evaluation.putBack(node, was, this.#blocks.get(node))
      if (this.#looped.has(node)) this.#evaluation.backInLoops([node])
      this.#solved.add(node)
    }
  }
  readonly #circleSolved = (places: readonly CellAt[], rounds: number, residual: number): void => {
    const evaluation = this.#evaluation,
      report: NonNullable<CellNode['iteration']> = {
        state: residual < this.#enough ? 'converged' : 'limit',
        rounds,
        ...(Number.isFinite(residual) ? { residual } : {}),
      }
    for (const at of places) {
      const node = this.#workings.cells.at(at.sheet, at.row, at.column)
      if (node === undefined) continue
      this.#remember(node)
      const { state, value, relies, iteration } = node
      evaluation.recordBefore(node, { state, value, relies, iteration })
      node.value = this.#rust.peek(at.sheet, at.row, at.column)
      node.state = 'calculated'
      node.relies = false
      node.iteration = report
      evaluation.backInLoops([node])
      this.#solved.add(node)
    }
  }
  #stop(): false {
    this.#isBeyond = true
    return false
  }
  #remember(node: CellNode): void {
    if (this.#blocks.has(node)) return
    this.#blocks.set(node, this.#evaluation.blockOf(node))
    if (this.#evaluation.loops.has(node)) this.#looped.add(node)
  }
  #leave(): Answer {
    this.#isBeyond = true
    return 'unsettled'
  }
  #tellBlock(node: CellNode): void {
    const block = this.#evaluation.blockOf(node),
      isSame = sameBlocks(this.#blocks.get(node), block),
      values: Scalar[] = []
    if (node.kind !== 'spilling') {
      if (!isSame) this.#rust.noteChanged(node)
      return
    }
    this.#answered.add(node)
    this.#rust.noteList(node, this.#workings.spills.settledSize(node))
    if (block === undefined) return
    const { rows, columns } = block
    for (let r = 0; r < rows; r++)
      for (let c = 0; c < columns; c++)
        values.push(shownIn(block, { row: node.row + r, column: node.column + c }, node))
    this.#rust.tellBlock({ rows, columns }, values)
    if (isSame && this.#workings.spills.fits(node)) return
    this.#resized.add(node)
    this.#rust.noteChanged(node)
  }
  #putBack(): void {
    for (const [node, was] of this.#evaluation.before) this.#evaluation.putBack(node, was, this.#blocks.get(node))
    for (const [node, { state, value }] of this.#moved) {
      node.state = state
      node.value = value
    }
    this.#evaluation.backInLoops([...this.#looped])
  }
}
const sameBlocks = (was: Block | undefined, now: Block | undefined): boolean =>
  was === now ||
  (was !== undefined &&
    now !== undefined &&
    was.rows === now.rows &&
    was.columns === now.columns &&
    now.values.every((value, i) => sameScalar(value, was.values[i] ?? null)))
const rangeOf = ({ sheet, row, column }: CellNode): Range => new Range(sheet, row, column, row, column)

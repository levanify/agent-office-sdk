import type { Calculation } from '../model/workbook.ts'
import type { Scalar } from '../model/cell.ts'
import { Range, type Block } from '../values/value.ts'
import type { CellNode } from './cell-node.ts'
import type { Evaluation } from './evaluation.ts'
import type { Answer, CellAt, ChangedCell, RustCells } from './rust-cells.ts'
import { shownIn } from './shown-cells.ts'
import type { Workings } from './workings.ts'

const mostCells = 5_000_000,
  mostRounds = 64,
  mostLinks = 400_000
interface Link {
  readonly range: Range
  readonly users: Iterable<CellNode>
}
export interface Edited {
  readonly changed: readonly ChangedCell[]
  readonly worked: number
  readonly solved: ReadonlySet<CellNode>
}
export class RustEditing {
  readonly #rust: RustCells
  readonly #workings: Workings
  readonly #evaluation: Evaluation
  #isBeyond = false
  readonly #lists = new Map<CellNode, Block | undefined>()
  readonly #looped: CellNode[] = []
  readonly #solved = new Set<CellNode>()
  constructor(rust: RustCells, workings: Workings, evaluation: Evaluation) {
    this.#rust = rust
    this.#workings = workings
    this.#evaluation = evaluation
  }
  get left(): readonly CellNode[] {
    return [...this.#lists.keys()]
  }
  run(seeds: ReadonlySet<CellNode>, settings: Calculation): Edited | undefined {
    const { cells, reads } = this.#workings,
      rust = this.#rust,
      evaluation = this.#evaluation
    for (const seed of seeds) if (!isSimple(seed)) return undefined
    cells.forgetLines()
    rust.beginChange()
    for (const seed of seeds) rust.touch(seed)
    if (!this.#reaches()) {
      rust.endChange(false)
      return undefined
    }
    evaluation.begin('editing', settings, false, false, true)
    reads.begin(new Set())
    this.#listen()
    const isDone = rust.changing(() => this.#isBeyond)
    evaluation.partnerWith(undefined)
    if (!isDone) {
      const stale = cells.all.filter((node) => node.calculates && rust.wasReached(node))
      this.#putBack()
      rust.endChange(false)
      for (const node of stale) node.value = rust.peek(node.sheet, node.row, node.column)
      cells.forgetLines()
      return undefined
    }
    evaluation.leaveLoops((node) => !this.#solved.has(node) && rust.wasReached(node))
    const { changed } = rust,
      worked = rust.endChange(true)
    cells.forgetLines()
    return { changed, worked, solved: this.#solved }
  }
  #reaches(): boolean {
    let links = this.#links()
    if (links.length > mostLinks) return false
    for (let round = 0; round < mostRounds; round++) {
      if (!this.#rust.reach(mostCells)) return false
      const left: Link[] = [],
        count = links.length
      for (const link of links) {
        if (!this.#rust.isTouched(link.range)) {
          left.push(link)
          continue
        }
        for (const user of link.users) {
          if (!user.calculates) continue
          if (user.kind === 'data table' || !user.usable) return false
          this.#rust.touch(user)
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
    for (let sheet = 0; sheet < cells.count; sheet++) found.push(...(cells.watched(sheet)?.watching() ?? []))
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
    })
    evaluation.partnerWith({
      look: (node) => {
        const value = rust.read(node.sheet, node.row, node.column)
        if (rust.isSettled(node.sheet, node.row, node.column)) node.value = value
      },
      tell: rust.tell,
    })
  }
  readonly #answer = (at: CellAt): Answer => {
    const node = this.#workings.cells.at(at.sheet, at.row, at.column)
    if (this.#isBeyond || node === undefined || node.kind === 'data table') return this.#leave()
    this.#keep(node)
    const answer = this.#evaluation.answer(node)
    return answer === 'unsettled' || (answer === 'settled' && !this.#tellBlock(node)) ? this.#leave() : answer
  }
  readonly #goRound = (places: readonly CellAt[]): boolean | 'waits' => {
    const evaluation = this.#evaluation,
      members = places.flatMap((at) => this.#workings.cells.at(at.sheet, at.row, at.column) ?? [])
    if (this.#isBeyond || members.some(({ kind }) => kind === 'data table')) return this.#stop()
    for (const node of members) {
      this.#keep(node)
      const was = evaluation.before.get(node)
      if (was !== undefined) evaluation.putBack(node, was, this.#lists.get(node))
      node.value = this.#rust.peek(node.sheet, node.row, node.column)
      evaluation.recordBefore(node, {
        state: node.state,
        value: node.value,
        relies: node.relies,
        iteration: node.iteration,
      })
    }
    this.#rust.hold(new Set(members))
    const isSolved = evaluation.solve(members)
    this.#rust.hold(new Set())
    if (isSolved === 'waits') return 'waits'
    if (!isSolved) return this.#stop()
    for (const node of members) {
      this.#rust.give(node, node.value)
      this.#solved.add(node)
    }
    for (const node of members) {
      if (node.kind !== 'spilling') continue
      if (!this.#tellBlock(node)) return this.#stop()
      this.#rust.spread(node)
    }
    return true
  }
  #stop(): false {
    this.#isBeyond = true
    return false
  }
  #keep(node: CellNode): void {
    if (this.#lists.has(node)) return
    this.#lists.set(node, this.#evaluation.blockOf(node))
    if (this.#evaluation.loops.has(node)) this.#looped.push(node)
  }
  #leave(): Answer {
    this.#isBeyond = true
    return 'unsettled'
  }
  #tellBlock(node: CellNode): boolean {
    if (node.kind !== 'spilling') return true
    const { spills } = this.#workings,
      size = spills.sizeOf(node),
      block = this.#evaluation.blockOf(node),
      rows = block?.rows ?? 1,
      columns = block?.columns ?? 1
    if (size.rows !== rows || size.columns !== columns) return false
    if (block === undefined) return true
    const values: Scalar[] = []
    for (let r = 0; r < rows; r++)
      for (let c = 0; c < columns; c++)
        values.push(shownIn(block, { row: node.row + r, column: node.column + c }, node))
    this.#rust.tellBlock({ rows, columns }, values)
    return true
  }
  #putBack(): void {
    for (const [node, was] of this.#evaluation.before) this.#evaluation.putBack(node, was, this.#lists.get(node))
    this.#evaluation.backInLoops(this.#looped)
  }
}
const rangeOf = ({ sheet, row, column }: CellNode): Range => new Range(sheet, row, column, row, column)
const isSimple = ({ kind }: CellNode): boolean => kind === 'typed' || kind === 'plain' || kind === 'block'

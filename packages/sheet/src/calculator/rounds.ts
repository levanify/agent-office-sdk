import type { IsOver, Steps } from '@office/core'
import { shownValue, type Result, type Scalar } from '../model/cell.ts'
import type { Workbook } from '../model/open-workbook.ts'
import { failures } from '../values/value.ts'
import { sameScalar } from './agreeing.ts'
import { resultOf, steps, type CellNode } from './cell-node.ts'
import type { Before, Evaluation, Mood } from './evaluation.ts'
import type { PlacedCell } from './moved-results.ts'
import { reachedFrom } from './table-plan.ts'
import { Trials } from './trials.ts'
import type { Workings } from './workings.ts'

const mostSpillRounds = 50
export class Rounds {
  readonly #book: Workbook
  readonly #evaluation: Evaluation
  readonly #workings: () => Workings
  readonly #caughtUp: () => Workings
  readonly #reopened = new Set<CellNode>()
  constructor(book: Workbook, evaluation: Evaluation, workings: () => Workings, caughtUp: () => Workings) {
    this.#book = book
    this.#evaluation = evaluation
    this.#workings = workings
    this.#caughtUp = caughtUp
  }
  readonly reopen = (node: CellNode): void => {
    this.#reopened.add(node)
  };
  *opening(nodes: readonly CellNode[], isOver: IsOver): Steps<void> {
    const { spills, reads } = this.#workings()
    this.#evaluation.begin('opening', this.#book.calculation, true)
    reads.begin(new Set())
    const left = yield* this.#withRust(nodes, isOver)
    for (const node of left) node.step = steps.waiting
    yield* this.#evaluation.running(left, isOver)
    for (const owner of this.#evaluation.before.keys()) if (owner.kind === 'spilling') spills.noteCramped(owner)
  }
  *#withRust(nodes: readonly CellNode[], isOver: IsOver): Steps<readonly CellNode[]> {
    const { cells } = this.#workings(),
      { rust } = cells
    if (rust === undefined) return nodes
    this.#evaluation.partnerWith({
      look: (node) => {
        const value = rust.read(node.sheet, node.row, node.column)
        if (cells.isGuest(node)) node.value = value
      },
      tell: rust.tell,
    })
    yield* rust.running(isOver)
    this.#evaluation.partnerWith(undefined, rust.lastOrder)
    cells.afterRust(rust)
    const { before } = this.#evaluation,
      left = cells.wakeAll(rust.unsure)
    for (const node of left) {
      const was = before.get(node) ?? this.#beforeOf(node)
      node.state = was.state
      node.value = was.value
      node.relies = was.relies
    }
    for (const node of cells.wakeAll([...rust.differing, ...cells.takeStale()]))
      this.#evaluation.recordBefore(node, this.#beforeOf(node))
    return left
  }
  #beforeOf(node: CellNode): Before {
    const cell = this.#workings().cells.cellOf(node)
    return { state: cell?.result?.state ?? 'none', value: shownValue(cell), relies: false }
  }
  evaluate(
    mood: Mood,
    nodes: readonly CellNode[],
    quietLoops: boolean,
    {
      draws = false,
      wanted = nodes,
      was,
      trying = false,
      seeds,
    }: {
      readonly seeds?: Iterable<CellNode>
      readonly trying?: boolean
      readonly draws?: boolean
      readonly wanted?: readonly CellNode[]
      readonly was?: ReadonlyMap<CellNode, Before>
    } = {},
  ): void {
    const { spills, ripple } = this.#workings()
    this.#evaluation.begin(mood, this.#book.calculation, quietLoops, draws, trying)
    if (was !== undefined) this.#evaluation.recall(was)
    if (mood !== 'editing') this.#workings().reads.begin(new Set())
    for (const node of nodes) node.step = steps.waiting
    if (seeds === undefined) this.#evaluation.run(wanted)
    else this.#evaluation.runMoved(nodes, seeds)
    let owners = [...this.#evaluation.before.keys()].filter((n) => n.kind === 'spilling')
    if (mood === 'opening') {
      for (const owner of owners) spills.noteCramped(owner)
      return
    }
    for (let round = 0; owners.length > 0; round++) {
      const seeds = owners.flatMap((owner) => spills.settle(owner)),
        next: CellNode[] = []
      if (seeds.length === 0) return
      ripple.from(seeds, (node) => {
        if (node.calculates) {
          node.step = steps.waiting
          next.push(node)
        }
      })
      if (!trying)
        for (const node of next)
          if (node.kind === 'data table' && this.#evaluation.given.has(node)) this.#reopened.add(node.owner ?? node)
      this.#evaluation.runMoved(next, seeds)
      owners = next.filter((n) => n.kind === 'spilling')
      if (round >= mostSpillRounds) {
        for (const owner of owners) this.#giveUp(owner)
        return
      }
    }
  }
  #trials(): Trials {
    return new Trials(this.#workings(), this.#evaluation, (nodes, wanted, given) => {
      const { given: before } = this.#evaluation
      this.#evaluation.given = given ? before : new Map()
      this.evaluate('editing', nodes, false, { wanted, trying: true })
      this.#evaluation.given = before
      return this.#evaluation.before
    })
  }
  readonly seek = <T>(
    input: PlacedCell,
    result: PlacedCell,
    work: (attempt: (value: Scalar) => Result | undefined) => T,
  ): T | 'apart' => {
    const { cells } = this.#caughtUp(),
      from = cells.keyed(input.sheet, input.row, input.column, true),
      to = cells.keyed(result.sheet, result.row, result.column, true),
      trials = this.#trials()
    return from === undefined || to === undefined || !trials.reaches(from, to)
      ? 'apart'
      : trials.run([from], reachedFrom(this.#workings().ripple, [from]), [to], (attempt) =>
          work((value) => {
            attempt([value])
            return resultOf(to)
          }),
        )
  }
  readonly suppose = <T>(
    inputs: readonly (PlacedCell & { readonly value: Scalar })[],
    work: () => T,
  ): T | undefined => {
    const from: CellNode[] = []
    for (const input of inputs) {
      const node = this.#caughtUp().cells.keyed(input.sheet, input.row, input.column, true)
      if (node === undefined) return undefined
      from.push(node)
    }
    const reached = reachedFrom(this.#workings().ripple, from)
    return this.#trials().run(from, reached, reached, (attempt) => {
      attempt(inputs.map((input) => input.value))
      return work()
    })
  }
  keepTables(nodes: readonly CellNode[], silent: ReadonlySet<CellNode>): void {
    const given = new Map(this.#evaluation.given)
    for (const node of nodes)
      if (node.kind === 'data table') {
        if (silent.has(node) && node.state === 'calculated') given.set(node, node.value)
        else given.delete(node)
      }
    this.#evaluation.given = given
  }
  workTables(mood: Mood, nodes: readonly CellNode[], unlimited: boolean): void {
    const owners = new Set(nodes.flatMap((n) => (n.kind === 'data table' && !n.usable ? [n.owner ?? n] : []))),
      { ripple, standing } = this.#workings()
    const takeReopened = (): void => {
      for (const owner of this.#reopened) owners.add(owner)
      this.#reopened.clear()
    }
    takeReopened()
    let left = standing.tableCount * 3
    for (const owner of owners) {
      owners.delete(owner)
      const was = new Map(this.#evaluation.before),
        block = left-- > 0 ? this.#trials().table(owner, unlimited) : undefined,
        given = new Map(this.#evaluation.given),
        own = [owner, ...[...owner.users].filter((n) => n.owner === owner)],
        next: CellNode[] = []
      let moved = false
      for (const node of own) {
        const before = given.get(node),
          now =
            block === undefined
              ? undefined
              : (block.at(node.at.row - owner.at.row, node.at.column - owner.at.column) ?? 0)
        if (now === undefined ? before === undefined : before !== undefined && sameScalar(before, now)) continue
        moved = true
        if (now === undefined) given.delete(node)
        else given.set(node, now)
      }
      if (moved)
        ripple.from(own, (node) => {
          if (node.calculates) next.push(node)
          if (node.kind === 'data table' && (node.owner ?? node) !== owner) owners.add(node.owner ?? node)
        })
      this.#evaluation.given = given
      this.evaluate(mood, next, false, { was })
      takeReopened()
    }
  }
  #giveUp(owner: CellNode): void {
    for (const follower of this.#workings().spills.drop(owner)) this.#evaluation.drop(follower)
    this.#evaluation.drop(owner)
    owner.state = 'calculated'
    owner.value = failures.spill
  }
}

import type { BesideCells } from '../model/beside-cells.ts'
import type { Scalar } from '../model/cell.ts'
import type { Calculation } from '../model/workbook.ts'
import { Block, type Range } from '../values/value.ts'
import { steps, type CellNode } from './cell-node.ts'
import type { Before, Evaluation } from './evaluation.ts'
import { roomFor } from './room.ts'
import { untold } from './standing.ts'
import { RustTrials } from './rust-trials.ts'
import { layoutOf, mostReached, planOf, reachedFrom, type TableLayout } from './table-plan.ts'
import type { Workings } from './workings.ts'

interface Kept extends Before {
  readonly kind: CellNode['kind']
}
type Evaluate = (
  nodes: readonly CellNode[],
  wanted: readonly CellNode[],
  withTables: boolean,
) => ReadonlyMap<CellNode, Before>
interface Outcome {
  readonly ranges: readonly Range[]
  readonly shown: ReadonlyMap<CellNode, Pick<CellNode, 'value' | 'usable'>>
}
type Attempt = (values: readonly Scalar[]) => Outcome | undefined
const mostMissed = 20
export class Trials {
  readonly #workings: Workings
  readonly #looking: Evaluation
  readonly #settings: Calculation
  readonly #evaluate: Evaluate
  constructor(workings: Workings, looking: Evaluation, settings: Calculation, evaluate: Evaluate) {
    this.#settings = settings
    this.#workings = workings
    this.#looking = looking
    this.#evaluate = evaluate
  }

  reaches(input: CellNode, result: CellNode): boolean {
    return reachedFrom(this.#workings.ripple, [input]).includes(result)
  }
  run<T>(
    inputs: readonly CellNode[],
    reached: readonly CellNode[],
    results: readonly CellNode[],
    work: (attempt: (values: readonly Scalar[]) => readonly CellNode[]) => T,
  ): T {
    const { reads, spills } = this.#workings,
      given = new Set(inputs),
      kept = new Map<CellNode, Kept>(),
      keeping = spills.keep()
    const keep = (node: CellNode, { state, value, relies, iteration }: Before): void => {
      if (!kept.has(node)) kept.set(node, { state, value, relies, iteration, kind: node.kind })
    }
    for (const node of reached) keep(node, node)
    const back = (): void => {
      keeping.back()
      for (const [node, { state, value, relies, kind, iteration }] of kept) {
        node.state = state
        node.value = value
        node.relies = relies
        node.iteration = iteration
        if (given.has(node)) node.kind = kind
        node.step = steps.done
      }
      reads.readTablesAgain()
    }
    const working = (): readonly CellNode[] => [...kept.keys()].filter((node) => node.calculates)
    try {
      return work((values) => {
        back()
        for (const [i, node] of inputs.entries()) {
          node.kind = 'typed'
          node.state = 'none'
          node.value = values[i] ?? null
        }
        const worked = working(),
          reachedHere = new Set(worked)
        for (const [node, before] of this.#evaluate(
          worked,
          [...worked.filter((node) => node.kind === 'spilling'), ...results.filter((node) => reachedHere.has(node))],
          false,
        ))
          keep(node, before)
        return worked
      })
    } finally {
      back()
      const all = working()
      this.#evaluate(all, all, true)
      back()
      keeping.end()
    }
  }
  table(owner: CellNode, unlimited: boolean): Block | undefined {
    const { cells, ripple } = this.#workings,
      layout = layoutOf(cells, owner),
      quick = layout === undefined ? 'beyond' : this.#throughRust(owner, layout, unlimited)
    if (quick !== 'beyond') return quick
    const plan = planOf(cells, ripple, owner, unlimited)
    if (plan === undefined || axesOf(plan).some((n) => n !== undefined && (!n.usable || plan.reached.includes(n))))
      return this.#untold(owner)
    const results = resultsOf(plan)
    return this.run(plan.inputs, plan.reached, results, (attempt) =>
      this.#tried(owner, plan, (values) => this.#outcome(attempt(values), results)),
    )
  }
  #untold(owner: CellNode): undefined {
    this.#workings.standing.tried(owner, untold())
  }
  #outcome(worked: readonly CellNode[], results: readonly CellNode[]): Outcome {
    return {
      ranges: worked.flatMap((node) => this.#lookedAt(node)),
      shown: new Map(results.map((node) => [node, { value: node.value, usable: node.usable }])),
    }
  }
  #throughRust(owner: CellNode, layout: TableLayout, unlimited: boolean): Block | undefined | 'beyond' {
    const { cells, ripple } = this.#workings,
      { rust } = cells
    if (rust?.isOpened !== true) return 'beyond'
    const axes = axesOf(layout).flatMap((n) => n ?? []),
      results = resultsOf(layout),
      most = mostReached(layout.trials, unlimited)
    if (axes.some((n) => !n.usable)) return this.#untold(owner)
    for (const node of this.#looking.before.keys()) rust.putAwake(node)
    const trying = { rust, workings: this.#workings, evaluation: this.#looking, settings: this.#settings, most },
      trials = new RustTrials(trying, layout.inputs, results)
    const count = { done: 0, missed: 0, round: 0 }
    const slowly = (values: readonly Scalar[]): Outcome | undefined => {
      if (count.done === 0 || count.missed++ === mostMissed) return undefined
      trials.end()
      const reached = ripple.within(layout.inputs, most)
      return reached === undefined
        ? undefined
        : this.run(layout.inputs, reached, results, (attempt) => this.#outcome(attempt(values), results))
    }
    const found = this.#tried(owner, layout, (values) => {
      const worked = trials.attempt(values)
      if (worked === undefined) return slowly(values)
      count.done++
      if (axes.some(trials.reaches)) count.round++
      return count.round > 0 ? undefined : this.#outcome(worked, results)
    })
    trials.end()
    return count.round > 0 ? this.#untold(owner) : count.done > 0 && count.missed <= mostMissed ? found : 'beyond'
  }
  #tried(owner: CellNode, layout: TableLayout, attempt: Attempt): Block | undefined {
    const { desk, standing } = this.#workings,
      { by, rows, columns, across, down, corner } = layout,
      axes = axesOf(layout),
      line = by === 'row' ? down : across,
      ranges = new Map<string, Range>(),
      asked = new Set<BesideCells>(),
      values = new Map<number, Scalar>(),
      known = new Map<string, Outcome>()
    let isFine = true
    desk.takeAsked()
    for (let i = 0; i < layout.trials && isFine; i++) {
      const r = by === 'both' ? Math.floor(i / columns) : i,
        c = i % columns,
        given = by === 'both' ? [across[c]?.value ?? null, down[r]?.value ?? null] : [axes[i]?.value ?? null],
        name = JSON.stringify(given),
        outcome = known.get(name) ?? attempt(given)
      if (outcome === undefined) return undefined
      for (const kind of desk.takeAsked()) asked.add(kind)
      if (!asked.has('draws')) known.set(name, outcome)
      for (const range of outcome.ranges) ranges.set(spanOf(range), range)
      const read = (node: CellNode | undefined, row: number, column: number): boolean => {
        const its = node && outcome.shown.get(node)
        values.set(row * columns + column, its?.value ?? null)
        return its?.usable !== false
      }
      isFine = by === 'both' ? read(corner, r, c) : line.every((n, k) => (by === 'row' ? read(n, k, i) : read(n, i, k)))
    }
    standing.tried(owner, { ranges: [...ranges.values()], asked })
    return isFine
      ? new Block(
          rows,
          columns,
          Array.from({ length: rows * columns }, (_, i) => values.get(i) ?? null),
          { rows, columns, rest: null },
        )
      : undefined
  }
  #lookedAt(node: CellNode): readonly Range[] {
    const block = node.kind === 'spilling' ? (this.#looking.blockOf(node) ?? this.#looking.crampedOf(node)) : undefined
    return [...[...(node.watching ?? [])].map((w) => w.range), ...(block === undefined ? [] : [roomFor(node, block)])]
  }
}
const axesOf = ({ by, across, down }: TableLayout): readonly (CellNode | undefined)[] =>
  by === 'both' ? [...across, ...down] : by === 'row' ? across : down
const resultsOf = ({ by, across, down, corner }: TableLayout): readonly CellNode[] =>
  (by === 'both' ? [corner] : by === 'row' ? down : across).flatMap((n) => n ?? [])
const spanOf = ({ sheet, fromRow, fromColumn, toRow, toColumn }: Range): string =>
  `${sheet}:${fromRow}:${fromColumn}:${toRow}:${toColumn}`

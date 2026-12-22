import type { BesideCells } from '../model/beside-cells.ts'
import type { Scalar } from '../model/cell.ts'
import { Block, type Range } from '../values/value.ts'
import { steps, type CellNode } from './cell-node.ts'
import type { Before } from './evaluation.ts'
import { roomFor } from './room.ts'
import { untold } from './standing.ts'
import { isWorkable, planOf, reachedFrom } from './table-plan.ts'
import type { Workings } from './workings.ts'

interface Kept extends Before {
  readonly kind: CellNode['kind']
}
type Evaluate = (
  nodes: readonly CellNode[],
  wanted: readonly CellNode[],
  withTables: boolean,
) => ReadonlyMap<CellNode, Before>
interface Looking {
  readonly blockOf: (node: CellNode) => Block | undefined
  readonly crampedOf: (node: CellNode) => Block | undefined
}
export class Trials {
  readonly #workings: Workings
  readonly #looking: Looking
  readonly #evaluate: Evaluate
  constructor(workings: Workings, looking: Looking, evaluate: Evaluate) {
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
      takeBackSpills = spills.keep()
    const keep = (node: CellNode, { state, value, relies, iteration }: Before): void => {
      if (!kept.has(node)) kept.set(node, { state, value, relies, iteration, kind: node.kind })
    }
    for (const node of reached) keep(node, node)
    const back = (): void => {
      takeBackSpills()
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
    }
  }
  table(owner: CellNode, unlimited: boolean): Block | undefined {
    const { cells, desk, ripple, standing } = this.#workings,
      plan = planOf(cells, ripple, owner),
      tried = new Map<string, Range>(),
      asked = new Set<BesideCells>()
    if (plan === undefined || (!unlimited && !isWorkable(plan))) {
      standing.tried(owner, untold())
      return undefined
    }
    const { by, rows, columns, across, down, corner } = plan,
      axes = by === 'both' ? [...across, ...down] : by === 'row' ? across : down
    if (axes.some((n) => n !== undefined && (!n.usable || plan.reached.includes(n)))) {
      standing.tried(owner, untold())
      return undefined
    }
    const values = new Map<number, Scalar>(),
      at = (r: number, c: number): number => r * columns + c
    const read = (node: CellNode | undefined, r: number, c: number): boolean => {
      values.set(at(r, c), node?.value ?? null)
      return node?.usable !== false
    }
    const line = by === 'row' ? down : across,
      results = (by === 'both' ? [corner] : line).flatMap((n) => n ?? [])
    const fine = this.run(plan.inputs, plan.reached, results, (attempt) => {
      desk.takeAsked()
      for (let i = 0; i < plan.trials; i++) {
        const r = by === 'both' ? Math.floor(i / columns) : i,
          c = i % columns,
          worked = attempt(
            by === 'both' ? [across[c]?.value ?? null, down[r]?.value ?? null] : [axes[i]?.value ?? null],
          )
        for (const kind of desk.takeAsked()) asked.add(kind)
        for (const node of worked)
          for (const range of this.#lookedAt(node))
            tried.set(`${range.sheet}:${range.fromRow}:${range.fromColumn}:${range.toRow}:${range.toColumn}`, range)
        if (by === 'both' ? !read(corner, r, c) : !line.every((n, k) => (by === 'row' ? read(n, k, i) : read(n, i, k))))
          return false
      }
      return true
    })
    standing.tried(owner, { ranges: [...tried.values()], asked })
    return fine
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

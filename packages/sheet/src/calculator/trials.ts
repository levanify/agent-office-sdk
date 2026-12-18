import type { Cell, Scalar } from '../model/cell.ts'
import { Block, Range } from '../values/value.ts'
import { steps, type CellNode, type State } from './cell-node.ts'
import type { Workings } from './workings.ts'

export interface Tried { readonly state: State; readonly value: Scalar }
interface Kept extends Tried { readonly node: CellNode; readonly kind: CellNode['kind']; readonly relies: boolean }
const mostWork = 3_000_000
const tableInputs = /^TABLE\((.?),(.?)\)$/

type Evaluate = (nodes: readonly CellNode[], wanted: readonly CellNode[], withTables: boolean) => void
export class Trials {
  readonly #workings: Workings
  readonly #evaluate: Evaluate
  constructor(workings: Workings, evaluate: Evaluate) { this.#workings = workings; this.#evaluate = evaluate }

  reaches(input: CellNode, result: CellNode): boolean { return this.#after([input]).includes(result) }
  run<T>(inputs: readonly CellNode[], results: readonly CellNode[], work: (attempt: (values: readonly Scalar[]) => void) => T): T {
    const reached = this.#after(inputs), given = new Set(inputs), all = reached.filter((n) => n.calculates), worked = all.filter((n) => !given.has(n)), wanted = results.filter((n) => worked.includes(n))
    const kept = reached.map((node): Kept => ({ node, state: node.state, value: node.value, kind: node.kind, relies: node.relies }))
    const back = (): void => { for (const { node, state, value, kind, relies } of kept) { node.state = state; node.value = value; node.kind = kind; node.relies = relies; node.step = steps.done } }
    try {
      return work((values) => {
        back()
        for (const [i, node] of inputs.entries()) { node.kind = 'typed'; node.state = 'none'; node.value = values[i] ?? null }
        this.#evaluate(worked, wanted, false)
      })
    } finally {
      back()
      this.#evaluate(all, all, true)
      back()
    }
  }
  table(owner: CellNode, unlimited: boolean): Block | undefined {
    const { cells, reads } = this.#workings, formula = cells.cellOf(owner)?.formula, [top, left] = reads.tableEdges(owner), wanted = inputsOf(formula)
    const [first, second] = (owner.program?.references ?? []).flatMap((r) => (r instanceof Range ? [r] : [])), { sheet, row, column } = owner.at
    if (top === undefined || left === undefined || wanted === undefined || first === undefined || row < 2 || column < 2) return undefined
    const inputs = [first, ...(wanted === 'both' && second !== undefined ? [second] : [])].flatMap((r) => cells.filled(r.sheet, r.fromRow, r.fromColumn) ?? [])
    const rows = left.toRow - row + 1, columns = top.toColumn - column + 1, across = this.#line(columns, (i) => cells.at(sheet, row - 1, column + i)), down = this.#line(rows, (i) => cells.at(sheet, row + i, column - 1))
    const reached = this.#after(inputs), axes = wanted === 'both' ? [...across, ...down] : wanted === 'row' ? across : down, trials = wanted === 'both' ? rows * columns : wanted === 'row' ? columns : rows
    if (inputs.length !== (wanted === 'both' ? 2 : 1) || !unlimited && reached.length * trials > mostWork || axes.some((n) => n !== undefined && (!n.usable || reached.includes(n)))) return undefined
    const values = new Map<number, Scalar>(), at = (r: number, c: number): number => r * columns + c, corner = cells.at(sheet, row - 1, column - 1)
    const read = (node: CellNode | undefined, r: number, c: number): boolean => { values.set(at(r, c), node?.value ?? null); return node?.usable !== false }
    const line = wanted === 'row' ? down : across, results = (wanted === 'both' ? [corner] : line).flatMap((n) => n ?? [])
    const fine = this.run(inputs, results, (attempt) => {
      for (let i = 0; i < trials; i++) {
        const r = wanted === 'both' ? Math.floor(i / columns) : i, c = i % columns
        attempt(wanted === 'both' ? [across[c]?.value ?? null, down[r]?.value ?? null] : [axes[i]?.value ?? null])
        if (wanted === 'both' ? !read(corner, r, c) : !line.every((n, k) => (wanted === 'row' ? read(n, k, i) : read(n, i, k)))) return false
      }
      return true
    })
    return fine ? new Block(rows, columns, Array.from({ length: rows * columns }, (_, i) => values.get(i) ?? null), { rows, columns, rest: null }) : undefined
  }
  #line(count: number, node: (i: number) => CellNode | undefined): readonly (CellNode | undefined)[] { return Array.from({ length: count }, (_, i) => node(i)) }
  #after(inputs: readonly CellNode[]): readonly CellNode[] {
    const found: CellNode[] = []
    this.#workings.ripple.from(inputs, (node) => { found.push(node) })
    return found
  }
}
function inputsOf(formula: Cell['formula']): 'both' | 'row' | 'column' | undefined {
  const text = formula?.parts.map((p) => (typeof p === 'string' ? p : '$')).join('') ?? '', found = tableInputs.exec(text)
  return found === null ? undefined : found[1] !== '' && found[2] !== '' ? 'both' : found[1] !== '' ? 'row' : found[2] !== '' ? 'column' : undefined
}

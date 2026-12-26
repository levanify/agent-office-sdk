import type { Range } from '../values/value.ts'

const mostRowsAtOnce = 1_048_577,
  mostColumnsAtOnce = 16_385
export class Gathered {
  readonly #known = new Map<number, Set<number>>()
  readonly #ends = ({ sheet, fromRow, fromColumn, toRow, toColumn }: Range): readonly [from: number, to: number] => [
    (sheet * mostRowsAtOnce + fromRow) * mostColumnsAtOnce + fromColumn,
    toRow * mostColumnsAtOnce + toColumn,
  ]
  has(range: Range): boolean {
    const [from, to] = this.#ends(range),
      known = this.#known.get(from)
    if (known?.has(to) === true) return true
    if (known === undefined) this.#known.set(from, new Set([to]))
    else known.add(to)
    return false
  }
  drop(range: Range): void {
    const [from, to] = this.#ends(range)
    this.#known.get(from)?.delete(to)
  }
  clear(): void {
    this.#known.clear()
  }
}

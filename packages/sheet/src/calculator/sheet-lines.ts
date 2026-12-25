import type { Range } from '../values/value.ts'
import { onlyValue, type CellGrid } from './cell-grid.ts'
import type { CellNode } from './cell-node.ts'
import { SheetLine, type Stretch } from './sheet-line.ts'

export interface PlacedLine {
  readonly line: SheetLine
  readonly wanted: Stretch
}
const rowOf = ({ at }: CellNode): number => at.row,
  columnOf = ({ at }: CellNode): number => at.column

export class SheetLines {
  readonly #grid: CellGrid
  readonly #nodes: readonly CellNode[]
  readonly #columns: (SheetLine | undefined)[] = []
  readonly #rows = new Map<number, SheetLine>()
  constructor(grid: CellGrid, nodes: readonly CellNode[]) {
    this.#grid = grid
    this.#nodes = nodes
  }
  get indexed(): number {
    return this.#all().filter((line) => line.indexed).length
  }
  note(node: CellNode): void {
    this.#columns[node.at.column]?.note(node)
    if (this.#rows.size > 0) this.#rows.get(node.at.row)?.note(node)
  }
  forget(now: number): void {
    for (const line of this.#all()) line.forget(now)
  }
  find(range: Range): PlacedLine | undefined {
    if (range.columns === 1)
      return {
        line: (this.#columns[range.fromColumn] ??= this.#column(range.fromColumn)),
        wanted: { from: range.fromRow, to: range.toRow },
      }
    if (range.rows !== 1) return undefined
    const line = this.#rows.get(range.fromRow) ?? this.#row(range.fromRow)
    this.#rows.set(range.fromRow, line)
    return { line, wanted: { from: range.fromColumn, to: range.toColumn } }
  }
  #all(): readonly SheetLine[] {
    return [...this.#rows.values(), ...this.#columns.flatMap((line) => line ?? [])]
  }
  #column(column: number): SheetLine {
    return new SheetLine(() => ({
      length: this.#grid.height,
      nodeAt: (row) => this.#nodes[this.#grid.at(row, column) - 1],
      plainAt: (row) => (this.#grid.at(row, column) === onlyValue ? this.#grid.valueAt(row, column) : null),
      placeOf: rowOf,
    }))
  }
  #row(row: number): SheetLine {
    return new SheetLine(() => ({
      length: this.#grid.width,
      nodeAt: (column) => this.#nodes[this.#grid.at(row, column) - 1],
      plainAt: (column) => (this.#grid.at(row, column) === onlyValue ? this.#grid.valueAt(row, column) : null),
      placeOf: columnOf,
    }))
  }
}

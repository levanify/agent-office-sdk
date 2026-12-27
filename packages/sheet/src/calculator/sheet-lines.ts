import type { Scalar } from '../model/cell.ts'
import type { Range } from '../values/value.ts'
import { asleep, onlyValue, type CellGrid } from './cell-grid.ts'
import type { CellNode } from './cell-node.ts'
import type { RustCells } from './rust-cells.ts'
import { SheetLine, type Stretch } from './sheet-line.ts'

export interface PlacedLine {
  readonly line: SheetLine
  readonly wanted: Stretch
}
const rowOf = ({ at }: CellNode): number => at.row,
  columnOf = ({ at }: CellNode): number => at.column

interface Sleeping {
  readonly number: number
  readonly rust: RustCells
}
export class SheetLines {
  readonly #sleeping: Sleeping | undefined
  readonly #grid: CellGrid
  readonly #nodes: readonly CellNode[]
  readonly #columns: (SheetLine | undefined)[] = []
  readonly #rows = new Map<number, SheetLine>()
  constructor(grid: CellGrid, nodes: readonly CellNode[], sleeping?: Sleeping) {
    this.#sleeping = sleeping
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
  clear(): void {
    this.#columns.length = 0
    this.#rows.clear()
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
  #plainAt(row: number, column: number): Scalar {
    const id = this.#grid.at(row, column)
    return id === onlyValue
      ? this.#grid.valueAt(row, column)
      : id === asleep && this.#sleeping !== undefined
        ? this.#sleeping.rust.peek(this.#sleeping.number, row, column)
        : null
  }
  #isReady(row: number, column: number): boolean {
    if (this.#sleeping?.rust.isRunning !== true) return true
    const { rust, number } = this.#sleeping,
      id = this.#grid.at(row, column),
      node = this.#nodes[id - 1]
    if (id !== asleep && (node?.calculates !== true || rust.isHeld(node))) return true
    if (!rust.isSettled(number, row, column)) return false
    if (node !== undefined && rust.isOpened) node.value = rust.peek(number, row, column)
    return true
  }
  #column(column: number): SheetLine {
    return new SheetLine(() => ({
      length: this.#grid.height,
      nodeAt: (row) => this.#nodes[this.#grid.at(row, column) - 1],
      plainAt: (row) => this.#plainAt(row, column),
      isReady: (row) => this.#isReady(row, column),
      placeOf: rowOf,
    }))
  }
  #row(row: number): SheetLine {
    return new SheetLine(() => ({
      length: this.#grid.width,
      nodeAt: (column) => this.#nodes[this.#grid.at(row, column) - 1],
      plainAt: (column) => this.#plainAt(row, column),
      isReady: (column) => this.#isReady(row, column),
      placeOf: columnOf,
    }))
  }
}

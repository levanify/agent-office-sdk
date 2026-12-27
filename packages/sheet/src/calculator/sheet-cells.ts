import type { SheetReader } from '../model/workbook.ts'
import { CellGrid } from './cell-grid.ts'
import type { CellNode, Home } from './cell-node.ts'
import type { RustCells } from './rust-cells.ts'
import { SheetLines } from './sheet-lines.ts'
import { WatchedRanges } from './watched-ranges.ts'

export const columnsInSheet = 16_385
export class SheetCells {
  readonly sheet: SheetReader
  readonly watched = new WatchedRanges()
  readonly #empty = new Map<number, CellNode>()
  #lines: SheetLines
  #home: Home
  #grid = new CellGrid()
  constructor(sheet: SheetReader, number: number, nodes: readonly CellNode[], rust: RustCells | undefined) {
    this.sheet = sheet
    this.#lines = new SheetLines(this.#grid, nodes, rust === undefined ? undefined : { number, rust })
    this.#home = { number, id: sheet.id, lines: this.#lines }
  }
  get grid(): CellGrid {
    return this.#grid
  }
  get home(): Home {
    return this.#home
  }
  get lines(): SheetLines {
    return this.#lines
  }
  close(): void {
    this.#empty.clear()
    this.#grid = new CellGrid()
    this.#lines = new SheetLines(this.#grid, [])
    this.#home = { ...this.#home, lines: this.#lines }
  }
  emptyAt(row: number, column: number): CellNode | undefined {
    return this.#empty.get(row * columnsInSheet + column)
  }
  keepEmpty(node: CellNode): void {
    this.#empty.set(node.at.row * columnsInSheet + node.at.column, node)
  }
  fill(node: CellNode): void {
    this.#empty.delete(node.at.row * columnsInSheet + node.at.column)
    this.grid.put(node.at.row, node.at.column, node.at.id)
  }
}

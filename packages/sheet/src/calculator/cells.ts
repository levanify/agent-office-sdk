import { shownValue, type Cell } from '../model/cell.ts'
import type { ColumnKey, RowKey, SheetId } from '../model/ids.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import type { ColumnIndex } from '../values/column-index.ts'
import type { Block, Range } from '../values/value.ts'
import { CellGrid } from './cell-grid.ts'
import { CellNode, steps } from './cell-node.ts'
import { SheetColumn } from './sheet-column.ts'
import { WatchedRanges } from './watched-ranges.ts'

const columnsInSheet = 16_385
export type ColumnReading = 'from an index' | 'cell by cell'
class SheetCells {
  readonly sheet: SheetReader
  readonly grid = new CellGrid()
  readonly watched = new WatchedRanges()
  readonly #empty = new Map<number, CellNode>()
  readonly #columns = new Map<number, SheetColumn>()
  constructor(sheet: SheetReader) { this.sheet = sheet }
  column(column: number): SheetColumn {
    const known = this.#columns.get(column) ?? new SheetColumn(column, this.grid)
    this.#columns.set(column, known)
    return known
  }
  get indexedColumns(): number { return [...this.#columns.values()].filter((c) => c.indexed).length }
  forgetIndexes(now: number): void { for (const column of this.#columns.values()) column.forget(now) }
  emptyAt(row: number, column: number): CellNode | undefined { return this.#empty.get(row * columnsInSheet + column) }
  keepEmpty(node: CellNode): void { this.#empty.set(node.at.row * columnsInSheet + node.at.column, node) }
  fill(node: CellNode): void { this.#empty.delete(node.at.row * columnsInSheet + node.at.column); this.grid.put(node.at.row, node.at.column, node.at.id) }
}
export class Cells {
  readonly #book: WorkbookReader
  readonly #sheets: readonly SheetCells[]
  readonly #numbers: ReadonlyMap<SheetId, number>
  readonly #nodes: CellNode[] = []
  readonly #readsColumns: ColumnReading
  #calculations = 0
  constructor(book: WorkbookReader, readsColumns: ColumnReading = 'from an index') {
    this.#book = book
    this.#readsColumns = readsColumns
    this.#sheets = book.sheets.map((s) => new SheetCells(s))
    this.#numbers = new Map(book.sheets.map((s, i) => [s.id, i]))
    for (const [sheet, cells] of this.#sheets.entries()) this.#fill(sheet, cells)
  }
  get count(): number { return this.#sheets.length }
  get all(): readonly CellNode[] { return this.#nodes }
  sheet(number: number): SheetReader | undefined { return this.#sheets[number]?.sheet }
  numberOf(id: SheetId): number | undefined { return this.#numbers.get(id) }
  numberNamed(name: string): number | undefined { const found = this.#book.sheetNamed(name); return found === undefined ? undefined : this.#numbers.get(found.id) }
  grid(sheet: number): CellGrid | undefined { return this.#sheets[sheet]?.grid }
  watched(sheet: number): WatchedRanges | undefined { return this.#sheets[sheet]?.watched }
  node(id: number): CellNode | undefined { return this.#nodes[id - 1] }
  at(sheet: number, row: number, column: number): CellNode | undefined {
    const on = this.#sheets[sheet], id = on?.grid.at(row, column) ?? 0
    return id === 0 ? on?.emptyAt(row, column) : this.#nodes[id - 1]
  }
  wanted(sheet: number, row: number, column: number): CellNode | undefined {
    const found = this.at(sheet, row, column)
    if (found !== undefined) return found
    const on = this.#sheets[sheet], rowKey = on?.sheet.rows.keyAt(row), columnKey = on?.sheet.columns.keyAt(column)
    if (on === undefined || rowKey === undefined || columnKey === undefined) return undefined
    const made = this.#make(sheet, on, row, column, rowKey, columnKey)
    on.keepEmpty(made)
    return made
  }
  filled(sheet: number, row: number, column: number): CellNode | undefined {
    const on = this.#sheets[sheet], made = this.wanted(sheet, row, column)
    if (made !== undefined && on !== undefined && on.grid.at(row, column) === 0) on.fill(made)
    return made
  }
  keyed(sheet: SheetId, row: RowKey, column: ColumnKey, make: boolean): CellNode | undefined {
    const number = this.#numbers.get(sheet), on = number === undefined ? undefined : this.#sheets[number], r = on?.sheet.rows.positionOf(row), c = on?.sheet.columns.positionOf(column)
    if (number === undefined || r === undefined || c === undefined) return undefined
    return make ? this.filled(number, r, c) : this.at(number, r, c)
  }
  indexed(range: Range, date1904: boolean): ColumnIndex | undefined { return range.columns === 1 && this.#readsColumns === 'from an index' ? this.#sheets[range.sheet]?.column(range.fromColumn).ask(range, this.#nodes, this.#calculations, date1904) : undefined }
  block(range: Range, read: () => Block): Block { return this.#sheets[range.sheet]?.column(range.fromColumn).block(range, this.#nodes, this.#calculations, read) ?? read() }
  get indexedColumns(): number { return this.#sheets.reduce((n, s) => n + s.indexedColumns, 0) }
  calculated(): void { this.#calculations++; for (const sheet of this.#sheets) sheet.forgetIndexes(this.#calculations) }
  cellOf(node: CellNode): Cell | undefined { return this.#sheets[node.at.sheet]?.sheet.cell(node.at.rowKey, node.at.columnKey) }
  each(range: Range, take: (node: CellNode) => void): void {
    const grid = this.#sheets[range.sheet]?.grid
    if (grid === undefined) return
    if (range.single) { const only = this.at(range.sheet, range.fromRow, range.fromColumn); if (only !== undefined) take(only); return }
    const rows = grid.filledRows
    for (let i = grid.firstFrom(range.fromRow); i < rows.length; i++) {
      const row = rows[i] ?? 0
      if (row > range.toRow) return
      const line = grid.row(row)
      if (line === undefined) continue
      for (let c = range.fromColumn, last = Math.min(range.toColumn, line.length - 1); c <= last; c++) { const id = line[c] ?? 0, node = id === 0 ? undefined : this.#nodes[id - 1]; if (node !== undefined) take(node) }
    }
  }
  #make(sheet: number, on: SheetCells, row: number, column: number, rowKey: RowKey, columnKey: ColumnKey): CellNode {
    const made = new CellNode({ id: this.#nodes.length + 1, sheet, row, column, sheetId: on.sheet.id, rowKey, columnKey }, on.column(column))
    this.#nodes.push(made)
    return made
  }
  #fill(number: number, on: SheetCells): void {
    const columns = new Map<ColumnKey, number | undefined>()
    for (const [rowKey, cells] of on.sheet.filledRows) {
      const row = on.sheet.rows.positionOf(rowKey)
      if (row === undefined) continue
      for (const [columnKey, cell] of cells) {
        if (!holdsSomething(cell)) continue
        let column = columns.get(columnKey)
        if (column === undefined) { column = on.sheet.columns.positionOf(columnKey); columns.set(columnKey, column) }
        if (column === undefined) continue
        const node = this.#make(number, on, row, column, rowKey, columnKey)
        on.grid.put(row, column, node.at.id)
        load(node, cell)
      }
    }
  }
}
const holdsSomething = (cell: Cell): boolean => cell.typed !== null || cell.formula !== undefined || cell.result !== undefined || cell.spilledFrom !== undefined
export function load(node: CellNode, cell: Cell | undefined): void {
  node.value = shownValue(cell)
  node.state = cell?.result?.state ?? 'none'
  node.step = steps.done
  node.relies = false
  if (cell?.spilledFrom !== undefined) { node.kind = 'shown'; return }
  switch (cell?.formula?.kind) {
    case undefined: node.kind = 'typed'; node.state = 'none'; return
    case 'plain': node.kind = 'plain'; return
    case 'array': node.kind = 'block'; return
    case 'dynamic': node.kind = 'spilling'; return
    case 'data_table': node.kind = 'data table'
  }
}

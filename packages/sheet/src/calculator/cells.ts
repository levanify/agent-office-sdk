import { atOnce, type Start, type Steps } from '@office/core'
import { shownValue, type Cell, type Scalar } from '../model/cell.ts'
import type { FormulaShape } from '../model/formula-shape.ts'
import { mostRows, type ColumnKey, type RowKey, type SheetId } from '../model/ids.ts'
import { walkCells } from '../model/row-cells.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import type { LineIndex } from '../values/line-index.ts'
import type { Block, Range } from '../values/value.ts'
import { asleep, CellGrid, onlyValue } from './cell-grid.ts'
import { CellNode, steps, type Home, type Place } from './cell-node.ts'
import type { PlacedCell } from './moved-results.ts'
import type { CellAt, RustCells } from './rust-cells.ts'
import { SheetLines } from './sheet-lines.ts'
import { WatchedRanges } from './watched-ranges.ts'

const columnsInSheet = 16_385,
  cellsAtOnce = 2_000
export const besideOwner = 0.5
interface LeftSaved {
  readonly owner: CellNode
  readonly to: number
}
interface Extent {
  readonly rows: number
  readonly columns: number
}
export interface SleepingSpill {
  readonly sheet: number
  readonly row: number
  readonly column: number
  rows: number
  columns: number
  count: number
}
export type LineReading = 'from an index' | 'cell by cell'
class SheetCells {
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
export class Cells {
  readonly #book: WorkbookReader
  readonly #sheets: readonly SheetCells[]
  readonly #numbers: ReadonlyMap<SheetId, number>
  readonly #nodes: CellNode[] = []
  readonly #readsLines: LineReading
  #calculations = 0
  #rust: RustCells | undefined
  #woken: (node: CellNode) => void = () => undefined
  readonly #guests = new Set<CellNode>()
  readonly #stale: CellAt[] = []
  constructor(
    book: WorkbookReader,
    readsLines: LineReading = 'from an index',
    start: Start = atOnce,
    rust?: RustCells,
  ) {
    this.#rust = rust
    this.#book = book
    this.#readsLines = readsLines
    this.#sheets = book.sheets.map((s, i) => new SheetCells(s, i, this.#nodes, rust))
    this.#numbers = new Map(book.sheets.map((s, i) => [s.id, i]))
    start(this.#filling())
  }
  *#filling(): Steps<void> {
    for (const cells of this.#sheets) yield* this.#fill(cells)
  }
  get rust(): RustCells | undefined {
    return this.#rust
  }
  readonly whenWoken = (woken: (node: CellNode) => void): void => {
    this.#woken = woken
  }
  readonly isGuest = (node: CellNode): boolean => this.#guests.has(node)
  readonly takeGuest = (node: CellNode): boolean => this.#guests.delete(node)
  close(): void {
    this.#rust = undefined
    this.#nodes.length = 0
    for (const sheet of this.#sheets) sheet.close()
  }
  get count(): number {
    return this.#sheets.length
  }
  get all(): readonly CellNode[] {
    return this.#nodes
  }
  sheet(number: number): SheetReader | undefined {
    return this.#sheets[number]?.sheet
  }
  numberOf(id: SheetId): number | undefined {
    return this.#numbers.get(id)
  }
  numberNamed(name: string): number | undefined {
    const found = this.#book.sheetNamed(name)
    return found === undefined ? undefined : this.#numbers.get(found.id)
  }
  grid(sheet: number): CellGrid | undefined {
    return this.#sheets[sheet]?.grid
  }
  watched(sheet: number): WatchedRanges | undefined {
    return this.#sheets[sheet]?.watched
  }
  node(id: number): CellNode | undefined {
    return this.#nodes[id - 1]
  }
  plain(sheet: number, row: number, column: number): Scalar | undefined {
    const grid = this.#sheets[sheet]?.grid,
      id = grid?.at(row, column)
    return id === onlyValue
      ? grid?.valueAt(row, column)
      : id === asleep
        ? this.#rust?.read(sheet, row, column)
        : undefined
  }
  idAt(sheet: number, row: number, column: number): number {
    return this.#rust === undefined ? (this.wanted(sheet, row, column)?.id ?? -1) : -1
  }
  at(sheet: number, row: number, column: number): CellNode | undefined {
    const on = this.#sheets[sheet],
      id = on?.grid.at(row, column) ?? 0
    if (id === 0) return on?.emptyAt(row, column)
    return id < 0 ? this.#ownNode(sheet, row, column) : this.#nodes[id - 1]
  }
  #wake(on: SheetCells, node: CellNode, rust: RustCells): void {
    const { sheet, row, column } = node
    on.grid.put(row, column, node.id)
    node.value = rust.peek(sheet, row, column)
    node.kind = wakingKind(this.shapeOf(node))
    const staysSaved = this.#isConfirmed
      ? this.cellOf(node)?.result?.state === 'saved'
      : this.#staysSaved(sheet, row, column)
    node.state = staysSaved ? 'saved' : 'calculated'
    node.rank = rust.orderAt(sheet, row, column)
    if (!rust.isOpened) this.#guests.add(node)
    this.#woken(node)
  }
  readonly wakeAll = (cells: readonly CellAt[]): readonly CellNode[] =>
    cells.flatMap(({ sheet, row, column }) => this.at(sheet, row, column) ?? [])
  readonly afterRust = (rust: RustCells): void => {
    for (const node of this.#guests) node.value = rust.peek(node.sheet, node.row, node.column)
    this.#guests.clear()
    for (const node of this.#nodes) if (node.calculates) node.rank = rust.orderAt(node.sheet, node.row, node.column)
    for (const node of this.#nodes)
      if (node.kind === 'shown' && node.owner !== undefined) node.rank = node.owner.rank + besideOwner
  }
  readonly takeStale = (): readonly CellAt[] => this.#stale.splice(0)
  readonly #leftSaved = new Map<number, LeftSaved[]>()
  readonly leaveSaved = (owner: CellNode, { rows, columns }: Extent): void => {
    for (let row = owner.row; row < owner.row + rows; row++) {
      const key = owner.sheet * mostRows + row,
        known = this.#leftSaved.get(key),
        its = { owner, to: owner.column + columns }
      if (known === undefined) this.#leftSaved.set(key, [its])
      else known.push(its)
    }
  }
  #isConfirmed = false
  #staysSaved(sheet: number, row: number, column: number): boolean {
    if (this.#leftSaved.size === 0) return false
    const saved = this.#leftSaved.get(sheet * mostRows + row),
      isIn = ({ owner, to }: LeftSaved): boolean =>
        column >= owner.column && column < to && this.#rust?.isOwned({ sheet, row, column }, owner) === true
    return saved?.some(isIn) === true
  }
  readonly eachAsleep = (take: (sheet: SheetId, row: RowKey, column: ColumnKey) => void): void => {
    if (this.#rust === undefined) return
    for (const { sheet, grid, home } of this.#sheets)
      for (const row of grid.filledRows) {
        const line = grid.row(row),
          rowKey = sheet.rows.keyAt(row)
        if (line === undefined || rowKey === undefined) continue
        for (let c = line.indexOf(asleep); c >= 0; c = line.indexOf(asleep, c + 1)) {
          const columnKey = sheet.columns.keyAt(c)
          if (columnKey !== undefined && !this.#staysSaved(home.number, row, c)) take(sheet.id, rowKey, columnKey)
        }
      }
    this.#leftSaved.clear()
    this.#isConfirmed = true
  }
  #ownNode(sheet: number, row: number, column: number): CellNode | undefined {
    const on = this.#sheets[sheet],
      rowKey = on?.sheet.rows.keyAt(row),
      columnKey = on?.sheet.columns.keyAt(column)
    if (on === undefined || rowKey === undefined || columnKey === undefined) return undefined
    const wasAsleep = on.grid.at(row, column) === asleep,
      value = on.grid.valueAt(row, column),
      made = this.#make(on, { row, column, rowKey, columnKey }, value)
    if (wasAsleep && this.#rust !== undefined) this.#wake(on, made, this.#rust)
    else on.grid.put(row, column, made.at.id)
    return made
  }
  readonly shows = (sheet: number, row: number, column: number, owner: CellNode): boolean =>
    this.#sheets[sheet]?.grid.at(row, column) === asleep
      ? this.#rust?.isOwned({ sheet, row, column }, owner) === true
      : this.at(sheet, row, column)?.owner === owner
  wanted(sheet: number, row: number, column: number): CellNode | undefined {
    const found = this.at(sheet, row, column)
    if (found !== undefined) return found
    const on = this.#sheets[sheet],
      rowKey = on?.sheet.rows.keyAt(row),
      columnKey = on?.sheet.columns.keyAt(column)
    if (on === undefined || rowKey === undefined || columnKey === undefined) return undefined
    const made = this.#make(on, { row, column, rowKey, columnKey })
    on.keepEmpty(made)
    return made
  }
  filled(sheet: number, row: number, column: number): CellNode | undefined {
    const on = this.#sheets[sheet],
      made = this.wanted(sheet, row, column)
    if (made !== undefined && on !== undefined && on.grid.at(row, column) === 0) on.fill(made)
    return made
  }
  keyed(sheet: SheetId, row: RowKey, column: ColumnKey, make: boolean): CellNode | undefined {
    const number = this.#numbers.get(sheet),
      on = number === undefined ? undefined : this.#sheets[number],
      r = on?.sheet.rows.positionOf(row),
      c = on?.sheet.columns.positionOf(column)
    if (number === undefined || r === undefined || c === undefined) return undefined
    return make ? this.filled(number, r, c) : this.at(number, r, c)
  }
  placed({ sheet, row, column }: PlacedCell): CellNode | undefined {
    return this.keyed(sheet, row, column, false)
  }
  indexed(range: Range, date1904: boolean): LineIndex | undefined {
    const found = this.#readsLines === 'cell by cell' ? undefined : this.#sheets[range.sheet]?.lines.find(range)
    if (found !== undefined) this.#rust?.gather(range)
    return found?.line.ask(found.wanted, this.#calculations, date1904)
  }
  block(range: Range, read: () => Block): Block {
    const found = this.#readsLines === 'cell by cell' ? undefined : this.#sheets[range.sheet]?.lines.find(range)
    if (found !== undefined) this.#rust?.gather(range)
    return found === undefined ? read() : found.line.block(found.wanted, this.#calculations, read)
  }
  get indexedLines(): number {
    return this.#sheets.reduce((n, s) => n + s.lines.indexed, 0)
  }
  readonly forgetLines = (): void => {
    for (const { lines } of this.#sheets) lines.clear()
  }
  readonly isAsleep = ({ sheet, row, column }: PlacedCell): boolean => {
    const on = this.#sheets[this.#numbers.get(sheet) ?? -1],
      r = on?.sheet.rows.positionOf(row),
      c = on?.sheet.columns.positionOf(column)
    return r !== undefined && c !== undefined && on?.grid.at(r, c) === asleep
  }
  readonly awake = ({ sheet, row, column }: CellAt): CellNode | undefined => {
    const id = this.#sheets[sheet]?.grid.at(row, column) ?? 0
    return id > 0 ? this.#nodes[id - 1] : undefined
  }
  calculated(): void {
    this.#calculations++
    for (const { lines } of this.#sheets) lines.forget(this.#calculations)
  }
  shapeOf(node: CellNode): FormulaShape | undefined {
    return this.#sheets[node.at.sheet]?.sheet.formulaShape?.(node.at.rowKey, node.at.columnKey)
  }
  cellOf(node: CellNode): Cell | undefined {
    return this.#sheets[node.at.sheet]?.sheet.cell(node.at.rowKey, node.at.columnKey)
  }
  each(
    range: Range,
    take: (node: CellNode) => void,
    plain?: (value: Scalar, row: number, column: number, isAsleep: boolean) => void,
  ): void {
    const grid = this.#sheets[range.sheet]?.grid
    if (grid === undefined) return
    if (range.single) {
      const only = this.at(range.sheet, range.fromRow, range.fromColumn)
      if (only !== undefined) take(only)
      return
    }
    const rows = grid.filledRows
    for (let i = grid.firstFrom(range.fromRow); i < rows.length; i++) {
      const row = rows[i] ?? 0
      if (row > range.toRow) return
      const line = grid.row(row)
      if (line === undefined) continue
      for (let c = range.fromColumn, last = Math.min(range.toColumn, line.length - 1); c <= last; c++) {
        const id = line[c] ?? 0,
          own = id < 0 && plain === undefined ? this.#ownNode(range.sheet, row, c) : undefined
        if (id < 0 && plain !== undefined) {
          plain(
            id === onlyValue ? grid.valueAt(row, c) : (this.#rust?.peek(range.sheet, row, c) ?? null),
            row,
            c,
            id === asleep,
          )
          continue
        }
        const node = own ?? (id > 0 ? this.#nodes[id - 1] : undefined)
        if (node !== undefined) take(node)
      }
    }
  }
  readonly asleepIn = (range: Range): number => {
    const grid = this.#rust === undefined ? undefined : this.#sheets[range.sheet]?.grid
    if (grid === undefined || range.single) return 0
    const rows = grid.filledRows
    let found = 0
    for (let i = grid.firstFrom(range.fromRow); i < rows.length; i++) {
      const row = rows[i] ?? 0
      if (row > range.toRow) break
      const line = grid.row(row),
        last = Math.min(range.toColumn, (line?.length ?? 0) - 1)
      for (let c = range.fromColumn; c <= last; c++) if (line?.[c] === asleep) found++
    }
    return found
  }
  readonly #spills = new Map<number, SleepingSpill>()
  readonly takeSpills = (): readonly SleepingSpill[] => {
    const all = [...this.#spills.values()]
    this.#spills.clear()
    return all
  }
  readonly wakeSpill = ({ sheet, row, column, rows, columns }: SleepingSpill): void => {
    const on = this.#sheets[sheet]
    if (on === undefined || this.#rust === undefined) return
    for (let r = row; r < row + rows; r++)
      for (let c = column; c < column + columns; c++) {
        const rowKey = on.sheet.rows.keyAt(r),
          columnKey = on.sheet.columns.keyAt(c)
        if (on.grid.at(r, c) !== asleep || rowKey === undefined || columnKey === undefined) continue
        if (!this.#rust.isOwned({ sheet, row: r, column: c }, { sheet, row, column })) continue
        const node = this.#make(on, { row: r, column: c, rowKey, columnKey })
        on.grid.put(r, c, node.id)
        load(node, this.cellOf(node))
      }
  }
  #sleepShown(on: SheetCells, rust: RustCells, row: number, columnKey: ColumnKey, cell: Cell): boolean {
    const column = on.sheet.columns.positionOf(columnKey),
      from = cell.spilledFrom,
      sheet = on.home.number
    if (column === undefined || from === undefined || from.row > row || from.column > column) return false
    const at = { sheet, row, column },
      key = (sheet * mostRows + from.row) * columnsInSheet + from.column,
      known = this.#spills.get(key) ?? { sheet, row: from.row, column: from.column, rows: 1, columns: 1, count: 0 }
    known.rows = Math.max(known.rows, row - from.row + 1)
    known.columns = Math.max(known.columns, column - from.column + 1)
    known.count++
    this.#spills.set(key, known)
    const state = cell.result?.state
    if (state !== 'saved' && state !== 'calculated') this.#stale.push(at)
    rust.putShown(at, from, shownValue(cell))
    on.grid.put(row, column, asleep)
    return true
  }
  #make(on: SheetCells, place: Omit<Place, 'id'>, value: Scalar = null): CellNode {
    const made = new CellNode(on.home, { id: this.#nodes.length + 1, ...place }, value)
    this.#nodes.push(made)
    return made
  }
  *#fill(on: SheetCells): Steps<void> {
    const columns = new Map<ColumnKey, number | undefined>()
    let left = cellsAtOnce
    for (const [rowKey, cells] of on.sheet.filledRows) {
      left -= cells.size
      if (left < 0) {
        left = cellsAtOnce
        yield
      }
      const row = on.sheet.rows.positionOf(rowKey)
      if (row === undefined) continue
      const placeOf = (columnKey: ColumnKey): number | undefined => {
        const known = columns.get(columnKey),
          column = known ?? on.sheet.columns.positionOf(columnKey)
        if (known === undefined) columns.set(columnKey, column)
        return column
      }
      const own = (columnKey: ColumnKey, cell: Cell): void => {
        const column = holdsSomething(cell) ? placeOf(columnKey) : undefined
        if (column === undefined) return
        const node = this.#make(on, { row, column, rowKey, columnKey })
        on.grid.put(row, column, node.at.id)
        load(node, cell)
      }
      const { precisionAsShown } = this.#book.calculation,
        rust = this.#rust,
        at = { sheet: on.home.number, sheetId: on.sheet.id, id: 0, row, rowKey }
      walkCells(cells, {
        ...(rust === undefined
          ? {}
          : {
              formula: (columnKey, shape, value, state) => {
                const column = shape.kind === 'plain' || shape.kind === 'dynamic' ? placeOf(columnKey) : undefined,
                  spot = column === undefined ? undefined : { ...at, column, columnKey }
                if (spot === undefined || !rust.takes(shape, spot)) return false
                if (state !== 'saved' && state !== 'calculated') this.#stale.push(spot)
                rust.putFormula(spot, value, shape)
                on.grid.put(row, spot.column, asleep)
                return true
              },
            }),
        value: (columnKey, value) => {
          const column = value === null || precisionAsShown ? undefined : placeOf(columnKey)
          if (column !== undefined) {
            on.grid.putValue(row, column, value)
            rust?.put({ sheet: at.sheet, row, column }, value)
          } else if (value !== null) {
            const cell = cells.get(columnKey)
            if (cell !== undefined) own(columnKey, cell)
          }
        },
        cell: (columnKey, cell) => {
          const column = isPlain(cell) && !precisionAsShown ? placeOf(columnKey) : undefined
          if (rust !== undefined && cell.spilledFrom !== undefined && this.#sleepShown(on, rust, row, columnKey, cell))
            return
          if (column !== undefined && holdsSomething(cell)) {
            const value = shownValue(cell)
            on.grid.putValue(row, column, value)
            if (value !== null) rust?.put({ sheet: at.sheet, row, column }, value)
          } else own(columnKey, cell)
        },
      })
    }
  }
}
const wakingKind = (shape: FormulaShape | undefined): 'shown' | 'spilling' | 'plain' =>
  shape === undefined ? 'shown' : shape.kind === 'dynamic' ? 'spilling' : 'plain'
const isPlain = (cell: Cell): boolean => cell.formula === undefined && cell.spilledFrom === undefined
const holdsSomething = (cell: Cell): boolean =>
  cell.typed !== null || cell.formula !== undefined || cell.result !== undefined || cell.spilledFrom !== undefined
export function load(node: CellNode, cell: Cell | undefined): void {
  node.value = shownValue(cell)
  node.state = cell?.result?.state ?? 'none'
  node.step = steps.done
  node.relies = false
  if (cell?.spilledFrom !== undefined) {
    node.kind = 'shown'
    return
  }
  switch (cell?.formula?.kind) {
    case undefined:
      node.kind = 'typed'
      node.state = 'none'
      return
    case 'plain':
      node.kind = 'plain'
      return
    case 'array':
      node.kind = 'block'
      return
    case 'dynamic':
      node.kind = 'spilling'
      return
    case 'data_table':
      node.kind = 'data table'
  }
}

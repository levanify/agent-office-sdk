import type { ErrorValue, Scalar } from '../model/cell.ts'
import type { Desk } from '../values/desk.ts'
import { Block, Lambda, LeftOut, Range, Several, failures, type Value } from '../values/value.ts'
import { sized } from './whole-lists.ts'
import type { Cells } from './cells.ts'
import type { Desktop } from './desktop.ts'
import type { RustCells } from './rust-cells.ts'

export interface LentPlace {
  readonly sheet: number
  readonly row: number
  readonly column: number
  readonly isPlain: boolean
}
const mostCells = 4_000_000
export class LentDesk implements Desk {
  readonly #desk: Desktop
  readonly #cells: Cells
  readonly #rust: RustCells
  #place: LentPlace = { sheet: 0, row: 1, column: 1, isPlain: true }
  constructor(desk: Desktop, cells: Cells, rust: RustCells) {
    this.#desk = desk
    this.#cells = cells
    this.#rust = rust
  }
  #work = 0
  get work(): number {
    return this.#work
  }
  readonly lend = (place: LentPlace, run: () => Value): Value | undefined => {
    const was = this.#place
    this.#place = place
    this.#work = 0
    try {
      return this.#desk.attempt(run)
    } finally {
      this.#place = was
    }
  }
  get sheet(): number {
    return this.#place.sheet
  }
  get row(): number {
    return this.#place.row
  }
  get column(): number {
    return this.#place.column
  }
  get plainFormula(): boolean {
    return this.#place.isPlain
  }
  get calculationGeneration(): 12 | 15 | undefined {
    return this.#desk.calculationGeneration
  }
  get legacyTextArguments(): boolean {
    return this.#desk.legacyTextArguments
  }
  get date1904(): boolean {
    return this.#desk.date1904
  }
  get sheetCount(): number {
    return this.#desk.sheetCount
  }
  get macRoman(): boolean {
    return this.onlyExcelKnows()
  }
  get today(): number {
    return this.onlyExcelKnows()
  }
  get now(): number {
    return this.onlyExcelKnows()
  }
  get title(): string {
    return this.onlyExcelKnows()
  }
  readonly onlyExcelKnows = (): never => this.#desk.onlyExcelKnows()
  readonly spend = (work: number): void => {
    this.#work += work
    this.#desk.spend(work)
  }
  readonly currencyRegion = this.onlyExcelKnows
  readonly random = this.onlyExcelKnows
  readonly testRecords = this.onlyExcelKnows
  readonly rangeNamed = this.onlyExcelKnows
  readonly pivotValue = this.onlyExcelKnows
  readonly about = this.onlyExcelKnows
  readonly sheetName = this.onlyExcelKnows
  readonly indexed = (): undefined => undefined
  readonly range = (
    sheet: number,
    fromRow: number,
    fromColumn: number,
    toRow: number,
    toColumn: number,
  ): Range | ErrorValue =>
    fromRow < 1 || fromColumn < 1 || toRow < fromRow || toColumn < fromColumn
      ? failures.reference
      : new Range(sheet, fromRow, fromColumn, toRow, toColumn)
  readonly extent = (range: Range): { readonly rows: number; readonly columns: number } => this.#desk.extent(range)
  readonly read = (range: Range, down: number, right: number): Scalar =>
    this.#rust.peek(range.sheet, range.fromRow + down, range.fromColumn + right)
  readonly visit = (range: Range, take: (value: Scalar, down: number, right: number) => boolean | undefined): void => {
    const { sheet, fromRow, fromColumn, toRow, toColumn } = range,
      grid = this.#cells.grid(sheet)
    if (grid === undefined) return
    if (range.single) {
      take(this.read(range, 0, 0), 0, 0)
      return
    }
    const rows = grid.filledRows
    for (let i = grid.firstFrom(fromRow); i < rows.length; i++) {
      const row = rows[i] ?? 0
      if (row > toRow) return
      const line = grid.row(row)
      if (line === undefined) continue
      const last = Math.min(toColumn, line.length - 1)
      this.spend((1 + Math.max(0, last - fromColumn + 1)) / 8)
      for (let c = fromColumn; c <= last; c++)
        if (line[c] !== 0 && take(this.#rust.peek(sheet, row, c), row - fromRow, c - fromColumn) === false) return
    }
  }
  readonly one = (value: Value): Scalar => {
    if (typeof value !== 'object' || value === null) return value
    if (value instanceof Range) {
      const { row, column } = this.#place
      if (value.single) return this.read(value, 0, 0)
      if (value.columns === 1 && row >= value.fromRow && row <= value.toRow)
        return this.read(value, row - value.fromRow, 0)
      if (value.rows === 1 && column >= value.fromColumn && column <= value.toColumn)
        return this.read(value, 0, column - value.fromColumn)
      return failures.value
    }
    if (value instanceof Block) return value.at(0, 0)
    if (value instanceof LeftOut) return null
    return value instanceof Several ? failures.value : value instanceof Lambda ? failures.calculation : value
  }
  readonly block = (value: Value): Block => {
    if (value instanceof Block) return value
    if (!(value instanceof Range) || value.single) return new Block(1, 1, [this.one(value)])
    const { rows, columns } = this.extent(value)
    if (rows * columns > mostCells) return this.onlyExcelKnows()
    this.spend((rows * columns) / 8)
    const values: Scalar[] = sized(rows * columns).fill(null)
    this.visit(value, (v, down, right) => {
      values[down * columns + right] = v
      return undefined
    })
    return new Block(value.rows, value.columns, values, { rows, columns, rest: null }, value)
  }
}

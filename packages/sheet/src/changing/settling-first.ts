import type { Cell } from '../model/cell.ts'
import { blockFormulasIn, fixedBlocksIn } from '../model/fixed-blocks.ts'
import type { ColumnKey, RowKey } from '../model/ids.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import { bookWith } from './view.ts'

type Settle = () => void
class Turned<Key, From, To> implements ReadonlyMap<Key, To> {
  readonly #from: ReadonlyMap<Key, From>
  readonly #turn: (from: From, key: Key) => To
  constructor(from: ReadonlyMap<Key, From>, turn: (from: From, key: Key) => To) {
    this.#from = from
    this.#turn = turn
  }
  get size(): number {
    return this.#from.size
  }
  [Symbol.iterator](): Generator<[Key, To], undefined> {
    return this.entries()
  }
  *entries(): Generator<[Key, To], undefined> {
    for (const [key, from] of this.#from) yield [key, this.#turn(from, key)]
    return undefined
  }
  *values(): Generator<To, undefined> {
    for (const [, to] of this.entries()) yield to
    return undefined
  }
  readonly has = (key: Key): boolean => this.#from.has(key)
  readonly get = (key: Key): To | undefined => {
    const from = this.#from.get(key)
    return from === undefined ? undefined : this.#turn(from, key)
  }
  readonly keys = (): MapIterator<Key> => this.#from.keys()
  readonly forEach = (take: (to: To, key: Key, all: ReadonlyMap<Key, To>) => void): void => {
    for (const [key, to] of this.entries()) take(to, key, this)
  }
}
function cellSettling(sheet: SheetReader, row: RowKey, column: ColumnKey, cell: Cell, settle: Settle): Cell {
  if (cell.formula === undefined && cell.spilledFrom === undefined && cell.result === undefined) return cell
  const now = (): Cell | undefined => {
      settle()
      return sheet.cell(row, column)
    },
    { typed, rich, style, formula, spilledFrom } = cell
  return {
    typed,
    rich,
    style,
    get result() {
      return now()?.result
    },
    get formula() {
      return formula?.kind === 'dynamic' ? now()?.formula : formula
    },
    get spilledFrom() {
      return spilledFrom === undefined ? undefined : now()?.spilledFrom
    },
  }
}
const isFree = (cell: Cell | undefined): boolean =>
  cell === undefined || (cell.typed === null && cell.formula === undefined && cell.spilledFrom === undefined)
function sheetSettling(sheet: SheetReader, settle: Settle): SheetReader {
  const line = (cells: ReadonlyMap<ColumnKey, Cell>, row: RowKey): ReadonlyMap<ColumnKey, Cell> =>
    new Turned(cells, (cell, column) => cellSettling(sheet, row, column, cell, settle))
  const whole = (): SheetReader => {
    if (sheet.maySpillTo?.() === true) settle()
    return sheet
  }
  const cell = (row: RowKey, column: ColumnKey): Cell | undefined => {
    const here = sheet.cell(row, column)
    if (here !== undefined && !isFree(here)) return cellSettling(sheet, row, column, here, settle)
    if (sheet.maySpillTo?.(row, column) === true) settle()
    return sheet.cell(row, column)
  }
  const { id, name, rows, columns, visibility, rowSizes, columnSizes, parts, part } = sheet
  return {
    id,
    name,
    rows,
    columns,
    visibility,
    rowSizes,
    columnSizes,
    parts,
    part,
    cell,
    cellsIn: (row) => {
      const cells = whole().cellsIn(row)
      return cells === undefined ? undefined : line(cells, row)
    },
    get filledRows() {
      return new Turned(whole().filledRows, line)
    },
    get used() {
      return whole().used
    },
    ...(sheet.hasFixedBlocks === undefined ? {} : { hasFixedBlocks: sheet.hasFixedBlocks }),
    fixedBlocks: () => fixedBlocksIn(sheet),
    blockFormulas: () => {
      const found = blockFormulasIn(sheet)
      if (!found.some(({ kind }) => kind === 'dynamic') && sheet.maySpillTo?.() !== true) return found
      settle()
      return blockFormulasIn(sheet)
    },
  }
}
export function settlingFirst(book: WorkbookReader, settle: Settle): WorkbookReader {
  const sheets = book.sheets.map((sheet) => sheetSettling(sheet, settle)),
    view = bookWith(book, sheets, (name) => {
      const found = book.sheetNamed(name)
      return sheets.find((s) => s.id === found?.id)
    })
  return {
    ...view,
    get calculator() {
      settle()
      return book.calculator
    },
  }
}

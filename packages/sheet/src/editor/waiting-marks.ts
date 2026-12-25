import type { Slow } from '@office/draw/editor'
import type { Area, Cell, Formula } from '../model/cell.ts'
import { FormulaShape } from '../model/formula-shape.ts'
import { columnKey, rowKey, type ColumnKey, type RowKey, type SheetId } from '../model/ids.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'

const wide = 2 ** 20,
  rowsInBlock = 256,
  mostBlocks = 64,
  perStep = 400
export const numberOfCell = (row: RowKey, column: ColumnKey): number => row * wide + column
export const keysOfNumber = (n: number): { readonly row: RowKey; readonly column: ColumnKey } => ({
  row: rowKey(Math.floor(n / wide)),
  column: columnKey(n % wide),
})
export const isUnsure = (cell: Cell): boolean =>
  cell.formula !== undefined &&
  (cell.result === undefined ||
    cell.result.state === 'may_be_old' ||
    cell.result.state === 'out_of_date' ||
    cell.result.state === 'missing')

export interface Reader {
  readonly sheet: SheetId
  readonly cell: number
}
interface RangeUse {
  readonly area: Area
  readonly by: Reader
}
class Many<Value> {
  readonly #sets = new Map<number, Set<Value>>()
  readonly at = (key: number): ReadonlySet<Value> | undefined => this.#sets.get(key)
  readonly add = (key: number, value: Value): void => {
    const set = this.#sets.get(key)
    if (set === undefined) this.#sets.set(key, new Set([value]))
    else set.add(value)
  }
  readonly forget = (key: number, gone: (value: Value) => boolean): void => {
    const set = this.#sets.get(key)
    for (const value of set ?? []) if (gone(value)) set?.delete(value)
  }
}
class SheetUses {
  readonly cells = new Many<Reader>()
  readonly blocks = new Many<RangeUse>()
  readonly tall = new Many<RangeUse>()
  readonly everywhere = new Many<RangeUse>()
}
interface Known {
  readonly means: FormulaShape | Formula
  readonly by: Reader
}
const sameArea = (a: Area, b: Area): boolean =>
  a === b ||
  (a.fromRow === b.fromRow && a.toRow === b.toRow && a.fromColumn === b.fromColumn && a.toColumn === b.toColumn)
export interface Scan {
  readonly unsure: number
  readonly formulas: number
}

export class Uses {
  readonly #sheets = new Map<SheetId, SheetUses>()
  readonly #known = new Map<SheetId, Map<number, Known>>()
  #axes = ''
  readonly scan = function* (this: Uses, book: WorkbookReader): Slow<Scan> {
    const axes = book.sheets
      .map((s) => `${s.id} ${s.rows.length} ${s.rows.runs.length} ${s.columns.runs.length}`)
      .join()
    if (axes !== this.#axes) {
      this.#sheets.clear()
      this.#known.clear()
      this.#axes = axes
    }
    let unsure = 0,
      formulas = 0,
      steps = 0
    for (const sheet of book.sheets) {
      const known = this.#known.get(sheet.id) ?? new Map<number, Known>(),
        seen = new Set<number>()
      this.#known.set(sheet.id, known)
      for (const [row, cells] of sheet.filledRows)
        for (const [column, cell] of cells) {
          if (++steps % perStep === 0) yield
          if (cell.formula === undefined) continue
          formulas++
          if (isUnsure(cell)) unsure++
          const at = numberOfCell(row, column),
            before = known.get(at),
            means = sheet.formulaShape?.(row, column) ?? cell.formula
          seen.add(at)
          if (before?.means === means) continue
          if (before !== undefined) this.#use(book, sheet, before, 'forget')
          const now = { means, by: before?.by ?? { sheet: sheet.id, cell: at } }
          known.set(at, now)
          this.#use(book, sheet, now, 'add')
        }
      if (seen.size !== known.size)
        for (const [at, use] of known)
          if (!seen.has(at)) {
            known.delete(at)
            this.#use(book, sheet, use, 'forget')
          }
    }
    return { unsure, formulas }
  }
  #of(sheet: SheetId): SheetUses {
    const uses = this.#sheets.get(sheet) ?? new SheetUses()
    this.#sheets.set(sheet, uses)
    return uses
  }
  #use(book: WorkbookReader, home: SheetReader, { means, by }: Known, way: 'add' | 'forget'): void {
    const { row, column } = keysOfNumber(by.cell),
      { parts } = means instanceof FormulaShape ? means.at(row, column) : means
    for (const part of parts) {
      if (typeof part === 'string') continue
      for (const sheet of sheetsOf(book, part.sheet ?? home.id, part.lastSheet)) {
        const uses = this.#of(sheet.id),
          { area } = part
        if (part.shape === 'cell') {
          const at = numberOfCell(area.fromRow, area.fromColumn)
          if (way === 'add') uses.cells.add(at, by)
          else uses.cells.forget(at, (old) => old === by)
          continue
        }
        const use = { area, by },
          places = blocksOf(sheet, area)
        const many = places === undefined ? uses.everywhere : places.tall ? uses.tall : uses.blocks
        for (const key of places?.keys ?? [0])
          if (way === 'add') many.add(key, use)
          else many.forget(key, (old) => old.by === by && sameArea(old.area, area))
      }
    }
  }
  readonly direct = function* (this: Uses, book: WorkbookReader, { sheet: id, cell }: Reader): Slow<readonly Reader[]> {
    const sheet = book.sheet(id),
      uses = this.#sheets.get(id),
      found = new Set<Reader>()
    if (sheet === undefined || uses === undefined) return []
    const { row, column } = keysOfNumber(cell),
      r = sheet.rows.positionOf(row) ?? 0,
      c = sheet.columns.positionOf(column) ?? 0
    let steps = 0
    for (const by of uses.cells.at(cell) ?? []) found.add(by)
    for (const set of [uses.blocks.at(blockOf(r, c)), uses.tall.at(c), uses.everywhere.at(0)])
      for (const use of set ?? []) {
        if (++steps % perStep === 0) yield
        if (holds(sheet, use.area, r, c)) found.add(use.by)
      }
    return [...found]
  }
  readonly after = function* (
    this: Uses,
    book: WorkbookReader,
    changed: readonly { readonly sheet: SheetId; readonly cell: number }[],
  ): Slow<ReadonlyMap<SheetId, ReadonlySet<number>>> {
    const found = new Map<SheetId, Set<number>>(),
      queue = [...changed]
    for (const { sheet, cell } of changed) {
      const { row, column } = keysOfNumber(cell)
      if (book.sheet(sheet)?.cell(row, column)?.formula !== undefined)
        found.set(sheet, (found.get(sheet) ?? new Set<number>()).add(cell))
    }
    for (let i = 0, steps = 0; i < queue.length; i++) {
      const next = queue[i],
        sheet = next === undefined ? undefined : book.sheet(next.sheet),
        uses = next === undefined ? undefined : this.#sheets.get(next.sheet)
      if (next === undefined || sheet === undefined || uses === undefined) continue
      const { row, column } = keysOfNumber(next.cell),
        r = sheet.rows.positionOf(row) ?? 0,
        c = sheet.columns.positionOf(column) ?? 0
      const meet = (by: Reader): void => {
        const here = found.get(by.sheet) ?? new Set<number>()
        if (here.has(by.cell)) return
        found.set(by.sheet, here.add(by.cell))
        queue.push(by)
      }
      for (const by of uses.cells.at(next.cell) ?? []) {
        if (++steps % perStep === 0) yield
        meet(by)
      }
      for (const set of [uses.blocks.at(blockOf(r, c)), uses.tall.at(c), uses.everywhere.at(0)])
        for (const use of set ?? []) {
          if (++steps % perStep === 0) yield
          if (holds(sheet, use.area, r, c)) meet(use.by)
        }
    }
    return found
  }
}
const blockOf = (row: number, column: number): number => Math.floor(row / rowsInBlock) * wide + column
function sheetsOf(book: WorkbookReader, first: SheetId, last: SheetId | undefined): readonly SheetReader[] {
  const from = book.sheets.findIndex((s) => s.id === first),
    to = last === undefined ? from : book.sheets.findIndex((s) => s.id === last)
  return from < 0 || to < 0 ? [] : book.sheets.slice(Math.min(from, to), Math.max(from, to) + 1)
}
function blocksOf(
  sheet: SheetReader,
  area: Area,
): { readonly tall: boolean; readonly keys: readonly number[] } | undefined {
  const a = sheet.rows.positionOf(area.fromRow) ?? 1,
    b = sheet.rows.positionOf(area.toRow) ?? a,
    c = sheet.columns.positionOf(area.fromColumn) ?? 1,
    d = sheet.columns.positionOf(area.toColumn) ?? c
  const top = Math.floor(Math.min(a, b) / rowsInBlock),
    bottom = Math.floor(Math.max(a, b) / rowsInBlock),
    left = Math.min(c, d),
    right = Math.max(c, d)
  if (right - left >= mostBlocks) return undefined
  const columns = Array.from({ length: right - left + 1 }, (_, i) => left + i)
  if (bottom - top >= mostBlocks) return { tall: true, keys: columns }
  return {
    tall: false,
    keys: columns.flatMap((column) => Array.from({ length: bottom - top + 1 }, (_, i) => (top + i) * wide + column)),
  }
}
function holds(sheet: SheetReader, area: Area, row: number, column: number): boolean {
  const a = sheet.rows.positionOf(area.fromRow),
    b = sheet.rows.positionOf(area.toRow),
    c = sheet.columns.positionOf(area.fromColumn),
    d = sheet.columns.positionOf(area.toColumn)
  return (
    a !== undefined &&
    b !== undefined &&
    c !== undefined &&
    d !== undefined &&
    row >= Math.min(a, b) &&
    row <= Math.max(a, b) &&
    column >= Math.min(c, d) &&
    column <= Math.max(c, d)
  )
}

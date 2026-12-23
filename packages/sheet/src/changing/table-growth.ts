import type { Box } from '../model/address.ts'
import { crosses, minus, span } from '../model/boxes.ts'
import type { Cell } from '../model/cell.ts'
import type { ColumnKey } from '../model/ids.ts'
import type { Table } from '../model/sheet-parts.ts'
import { addAll } from '../model/extremes.ts'
import { tableBoxes } from '../model/table-area.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import { cellsContinued, columnFormula, rowsNear } from '../calculator/column-formula.ts'
import { besideTable, fitsApart } from './kept-apart.ts'
import type { Write } from './writes.ts'

type Landing = Pick<Write, 'row' | 'column'> & { readonly filled: boolean }
const holds = (cell: Cell | undefined): boolean =>
  cell !== undefined && (cell.typed !== null || cell.formula !== undefined || cell.spilledFrom !== undefined)
const within = (at: number, from: number, to: number): boolean => at >= from && at <= to
export class Arriving {
  readonly #written = new Set<string>()
  readonly #columns = new Map<number, number[]>()
  readonly #rows = new Map<number, number[]>()
  constructor(sheet: SheetReader, landings: readonly Landing[]) {
    for (const { row, column, filled } of landings) {
      const down = sheet.rows.positionOf(row),
        across = sheet.columns.positionOf(column)
      if (down === undefined || across === undefined) continue
      this.#written.add(`${down}/${across}`)
      if (!filled || holds(sheet.cell(row, column))) continue
      const inRow = this.#columns.get(down),
        inColumn = this.#rows.get(across)
      if (inRow === undefined) this.#columns.set(down, [across])
      else inRow.push(across)
      if (inColumn === undefined) this.#rows.set(across, [down])
      else inColumn.push(down)
    }
  }
  static of(sheet: SheetReader, writes: readonly Write[]): Arriving {
    return new Arriving(
      sheet,
      writes.map(({ row, column, content }) => ({
        row,
        column,
        filled: content.typed !== undefined || content.formula !== undefined,
      })),
    )
  }
  static with(
    sheet: SheetReader,
    list: readonly (Pick<Write, 'row' | 'column'> & Pick<Cell, 'typed' | 'formula'>)[],
  ): Arriving {
    return new Arriving(
      sheet,
      list.map((c) => ({ ...c, filled: c.typed !== null || c.formula !== undefined })),
    )
  }
  readonly reaches = (line: Box): boolean =>
    (line.fromRow === line.toRow
      ? this.#columns.get(line.fromRow)?.some((at) => within(at, line.fromColumn, line.toColumn))
      : this.#rows.get(line.fromColumn)?.some((at) => within(at, line.fromRow, line.toRow))) === true
  readonly inTheWay = (sheet: SheetReader, line: Box): readonly Box[] =>
    span(line.fromRow, line.toRow).flatMap((row) =>
      span(line.fromColumn, line.toColumn).flatMap((column) => {
        const down = sheet.rows.keyAt(row),
          across = sheet.columns.keyAt(column)
        return down === undefined ||
          across === undefined ||
          this.#written.has(`${row}/${column}`) ||
          !holds(sheet.cell(down, across))
          ? []
          : [{ fromRow: row, toRow: row, fromColumn: column, toColumn: column }]
      }),
    )
}
const under = (box: Box): Box => ({ ...box, fromRow: box.toRow + 1, toRow: box.toRow + 1 })
const beside = (box: Box): Box => ({ ...box, fromColumn: box.toColumn + 1, toColumn: box.toColumn + 1 })
const edges = (box: Box, totals: boolean): readonly Box[] => [...(totals ? [] : [under(box)]), beside(box)]
export const newEdges = (box: Box, was: Box | undefined, totals: boolean): readonly Box[] =>
  edges(box, totals).flatMap((line) =>
    (was === undefined ? [] : edges(was, totals)).reduce<readonly Box[]>(
      (left, old) => left.flatMap((part) => minus(part, old)),
      [line],
    ),
  )
export const tablesBeside = (sheet: SheetReader, boxes: readonly Box[]): readonly Table['id'][] =>
  tableBoxes(sheet).flatMap(({ table, box }) =>
    edges(box, table.totals).some((line) => boxes.some((b) => crosses(line, b))) ? [table.id] : [],
  )
export const edgesOpened = (sheet: SheetReader, at: number, way: 'rows' | 'columns'): readonly Box[] =>
  tableBoxes(sheet).flatMap(({ table, box }) =>
    way === 'rows'
      ? table.totals || at !== box.toRow + 1
        ? []
        : [under(box)]
      : at > box.fromColumn && at <= box.toColumn + 1
        ? [beside(box)]
        : [],
  )
const firstLeft = (from: number, lines: readonly (readonly [number, number])[]): number =>
  [...lines].sort(([a], [b]) => a - b).reduce((at, [first, last]) => (within(at, first, last) ? last + 1 : at), from)
export const edgesClosed = (sheet: SheetReader, doomed: readonly Box[], way: 'rows' | 'columns'): readonly Box[] =>
  tableBoxes(sheet).flatMap(({ table, box }) => {
    if (way === 'rows' && table.totals) return []
    const line = way === 'rows' ? box.toRow + 1 : box.toColumn + 1,
      next = firstLeft(
        line,
        doomed.map((d) => (way === 'rows' ? [d.fromRow, d.toRow] : [d.fromColumn, d.toColumn])),
      )
    return next === line
      ? []
      : [way === 'rows' ? { ...box, fromRow: next, toRow: next } : { ...box, fromColumn: next, toColumn: next }]
  })
export const edgesMoved = (
  sheet: SheetReader,
  goes: (box: Box) => Box | 'gone' | undefined,
  stays: boolean,
): readonly Box[] =>
  tableBoxes(sheet).flatMap(({ table, box }) => {
    const next = goes(box)
    return next === undefined || next === 'gone' ? [] : newEdges(next, stays ? box : undefined, table.totals)
  })
export const linesContinued = (
  sheet: SheetReader,
  coming: readonly (Pick<Write, 'row' | 'column'> & { readonly formula?: unknown })[],
): readonly Box[] =>
  tableBoxes(sheet).flatMap(({ table, box, firstData, lastData }) => {
    const near = new Set(
        rowsNear({ firstData, lastData }, lastData + 1, lastData + 1).flatMap((at) => sheet.rows.keyAt(at) ?? []),
      ),
      arriving = coming.filter((c) => c.formula !== undefined && near.has(c.row))
    return !table.totals &&
      table.columns.some(({ column }) => arriving.filter((c) => c.column === column).length * 2 > near.size)
      ? [under(box)]
      : []
  })
export interface Growth {
  readonly way: 'down' | 'right'
  readonly line: Box
  readonly box: Box
}
export interface Grown {
  readonly next: Growth | undefined
  readonly stopped: readonly Box[]
}
export function growthOf(sheet: SheetReader, table: Table, box: Box, arriving: Arriving): Grown {
  const stopped: Box[] = []
  for (const line of edges(box, table.totals)) {
    if (!arriving.reaches(line)) continue
    const way = line.fromRow > box.toRow ? 'down' : 'right',
      whole = { ...box, toRow: Math.max(box.toRow, line.toRow), toColumn: Math.max(box.toColumn, line.toColumn) },
      found = arriving.inTheWay(sheet, line)
    if (found.length === 0 && fitsApart({ kind: 'table', box: whole }, besideTable(sheet, table.name)))
      return { next: { way, line, box: whole }, stopped }
    addAll(stopped, found)
  }
  return { next: undefined, stopped }
}
export interface GrownTable {
  readonly table: Table
  readonly taken: readonly Box[]
  readonly read: readonly Box[]
  readonly columns: readonly ColumnKey[]
}
export const growthsBy = (book: WorkbookReader, sheet: SheetReader, arriving: Arriving): readonly GrownTable[] =>
  tableBoxes(sheet).map(({ table, box, firstData, lastData }) => {
    const read: Box[] = [],
      taken: Box[] = [],
      columns: ColumnKey[] = [],
      near = rowsNear({ firstData, lastData }, lastData + 1, lastData + 1)
    let now = box
    for (;;) {
      const { next, stopped } = growthOf(sheet, table, now, arriving)
      addAll(read, stopped)
      if (next === undefined) return { table, taken, read, columns }
      const { line } = next,
        added = next.way === 'right' ? sheet.columns.keyAt(line.fromColumn) : undefined
      taken.push(line)
      if (added !== undefined) columns.push(added)
      if (next.way === 'right' && table.headings) read.push({ ...line, toRow: line.fromRow })
      if (next.way === 'down') {
        addAll(read, cellsContinued(sheet, table, { firstData, lastData }, lastData + 1, lastData + 1))
        for (const { column, formula } of table.columns) {
          const at =
            formula === undefined && columnFormula(book, sheet, column, near) === undefined
              ? undefined
              : sheet.columns.positionOf(column)
          if (at !== undefined) read.push({ ...line, fromColumn: at, toColumn: at })
        }
      }
      addAll(read, newEdges(next.box, now, table.totals))
      now = next.box
    }
  })

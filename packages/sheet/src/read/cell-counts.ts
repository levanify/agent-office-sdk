import type { Box } from '../model/address.ts'
import type { Cell } from '../model/cell.ts'
import type { SheetReader } from '../model/workbook.ts'

export interface Counted { readonly typed: number; readonly worked: number }
const enoughByHand = 200_000
const lookAt = (cell: Cell): Counted => ({ typed: cell.formula === undefined && typeof cell.typed === 'number' ? 1 : 0, worked: cell.formula === undefined ? 0 : 1 })

export function eachFilled(sheet: SheetReader, box: Box, look: (cell: Cell, row: number, column: number) => void): void {
  const { fromRow, toRow, fromColumn, toColumn } = box
  const few = toColumn - fromColumn < 8 ? Array.from({ length: toColumn - fromColumn + 1 }, (_, i) => ({ column: fromColumn + i, key: sheet.columns.keyAt(fromColumn + i) })) : undefined
  const line = (row: number, cells: SheetReader['filledRows'] extends ReadonlyMap<unknown, infer Line> ? Line | undefined : never): void => {
    if (few !== undefined) { for (const { column, key } of few) { const cell = key === undefined ? undefined : cells?.get(key); if (cell !== undefined) look(cell, row, column) } return }
    for (const [key, cell] of cells ?? []) { const column = sheet.columns.positionOf(key); if (column !== undefined && column >= fromColumn && column <= toColumn) look(cell, row, column) }
  }
  if (toRow - fromRow < sheet.filledRows.size) for (let row = fromRow; row <= toRow; row++) { const key = sheet.rows.keyAt(row); if (key !== undefined) line(row, sheet.cellsIn(key)) }
  else for (const [key, cells] of sheet.filledRows) { const row = sheet.rows.positionOf(key); if (row !== undefined && row >= fromRow && row <= toRow) line(row, cells) }
}
function before(rows: readonly number[], row: number): number {
  let from = 0, to = rows.length
  while (from < to) { const middle = from + to >> 1; if ((rows[middle] ?? row) < row) from = middle + 1; else to = middle }
  return from
}
class Line {
  readonly #rows: number[] = []
  readonly #typed = [0]
  readonly #worked = [0]
  add(row: number, { typed, worked }: Counted): void {
    this.#rows.push(row)
    this.#typed.push((this.#typed.at(-1) ?? 0) + typed)
    this.#worked.push((this.#worked.at(-1) ?? 0) + worked)
  }
  between(first: number, last: number): Counted {
    const from = before(this.#rows, first), to = before(this.#rows, last + 1)
    return { typed: (this.#typed[to] ?? 0) - (this.#typed[from] ?? 0), worked: (this.#worked[to] ?? 0) - (this.#worked[from] ?? 0) }
  }
}
function linesOf(sheet: SheetReader): ReadonlyMap<number, Line> {
  const lines = new Map<number, Line>(), rows = [...sheet.filledRows].flatMap(([key, cells]) => { const row = sheet.rows.positionOf(key); return row === undefined ? [] : [{ row, cells }] }).sort((a, b) => a.row - b.row)
  for (const { row, cells } of rows) for (const [key, cell] of cells) {
    const column = sheet.columns.positionOf(key)
    if (column === undefined) continue
    const line = lines.get(column) ?? new Line()
    line.add(row, lookAt(cell))
    lines.set(column, line)
  }
  return lines
}
export class CellCounts {
  readonly #lines = new Map<string, ReadonlyMap<number, Line>>()
  #byHand = 0
  of(sheet: SheetReader, box: Box): Counted {
    const total = { typed: 0, worked: 0 }, add = ({ typed, worked }: Counted): void => { total.typed += typed; total.worked += worked }
    if (this.#byHand < enoughByHand) { eachFilled(sheet, box, (cell) => { this.#byHand++; add(lookAt(cell)) }); this.#byHand += 1 + Math.min(box.toRow - box.fromRow, sheet.filledRows.size); return total }
    const lines = this.#lines.get(sheet.id) ?? linesOf(sheet), wanted = box.toColumn - box.fromColumn < lines.size ? Array.from({ length: box.toColumn - box.fromColumn + 1 }, (_, i) => box.fromColumn + i) : [...lines.keys()].filter((c) => c >= box.fromColumn && c <= box.toColumn)
    this.#lines.set(sheet.id, lines)
    for (const column of wanted) { const line = lines.get(column); if (line !== undefined) add(line.between(box.fromRow, box.toRow)) }
    return total
  }
}

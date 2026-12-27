import type { Scalar } from '../model/cell.ts'
import type { Desk } from './desk.ts'
import { Block, Range } from './value.ts'

const mostCells = 4_000_000
export function made(desk: Desk, rows: number, columns: number, at: (row: number, column: number) => Scalar): Block {
  if (rows * columns > mostCells) return desk.onlyExcelKnows()
  const values: Scalar[] = []
  for (let r = 0; r < rows; r++) for (let c = 0; c < columns; c++) values.push(at(r, c))
  return new Block(rows, columns, values)
}
export const spelledOut = (desk: Desk, from: Block): Block =>
  (from.filled.rows === from.rows && from.filled.columns === from.columns) || from.filled.rest === null
    ? from
    : made(desk, from.rows, from.columns, (r, c) => from.at(r, c))
export const endsInBlanks = ({ rows, columns, filled }: Block): boolean =>
  filled.rest === null && (filled.rows < rows || filled.columns < columns)

export function part(from: Range | Block, down: number, right: number, rows: number, columns: number): Range | Block {
  if (from instanceof Range)
    return new Range(
      from.sheet,
      from.fromRow + down,
      from.fromColumn + right,
      from.fromRow + down + rows - 1,
      from.fromColumn + right + columns - 1,
    )
  const { filled } = from,
    tall = Math.max(0, Math.min(rows, filled.rows - down)),
    wide = Math.max(0, Math.min(columns, filled.columns - right)),
    values: Scalar[] = []
  for (let r = 0; r < tall; r++) for (let c = 0; c < wide; c++) values.push(from.at(down + r, right + c))
  return new Block(rows, columns, values, { rows: tall, columns: wide, rest: filled.rest })
}
export function rowsOf(from: Block, rows: readonly number[], more = 0): Block {
  const { columns, rest } = from.filled,
    values: Scalar[] = []
  for (const r of rows) for (let c = 0; c < columns; c++) values.push(from.at(r, c))
  return new Block(rows.length + more, from.columns, values, { rows: rows.length, columns, rest })
}
export function columnsOf(from: Block, columns: readonly number[], more = 0): Block {
  const { rows, rest } = from.filled,
    values: Scalar[] = []
  for (let r = 0; r < rows; r++) for (const c of columns) values.push(from.at(r, c))
  return new Block(from.rows, columns.length + more, values, { rows, columns: columns.length, rest })
}

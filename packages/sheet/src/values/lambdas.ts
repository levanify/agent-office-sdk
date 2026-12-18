import type { Scalar } from '../model/cell.ts'
import type { Desk } from './desk.ts'
import { Block, Range, failures, type Value } from './value.ts'

export function single(result: Value, desk: Desk): Scalar {
  if (result instanceof Block && (result.rows > 1 || result.columns > 1) || result instanceof Range && !result.single) return failures.calculation
  return desk.one(result) ?? 0
}
export const part = (from: Value, block: Block, row: number, column: number): Value =>
  from instanceof Range ? new Range(from.sheet, from.fromRow + row, from.fromColumn + column, from.fromRow + row, from.fromColumn + column) : block.at(row, column)
export const rowPart = (from: Value, block: Block, row: number): Value =>
  from instanceof Range ? new Range(from.sheet, from.fromRow + row, from.fromColumn, from.fromRow + row, from.toColumn) : new Block(1, block.columns, Array.from({ length: block.columns }, (_, c) => block.at(row, c)))
export const columnPart = (from: Value, block: Block, column: number): Value =>
  from instanceof Range ? new Range(from.sheet, from.fromRow, from.fromColumn + column, from.toRow, from.fromColumn + column) : new Block(block.rows, 1, Array.from({ length: block.rows }, (_, r) => block.at(r, column)))

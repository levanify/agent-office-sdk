import type { ErrorValue, Scalar } from '../model/cell.ts'
import { spelledOut } from './block-parts.ts'
import type { Desk } from './desk.ts'
import { failures, isFailure, type Block } from './value.ts'

const longest = 1_048_576
export function inOneLine(desk: Desk, given: Block, leavesOut: number, byColumn: boolean): readonly Scalar[] | ErrorValue {
  const how = Math.trunc(leavesOut), blanks = how === 1 || how === 3, errors = how >= 2, found: Scalar[] = []
  if (how < 0 || how > 3) return failures.value
  const from = spelledOut(desk, given), rows = blanks ? from.filled.rows : from.rows, columns = blanks ? from.filled.columns : from.columns
  if (!blanks && rows * columns > longest) return failures.number
  const take = (value: Scalar): void => { if (!(blanks && value === null) && !(errors && isFailure(value))) found.push(value) }
  if (byColumn) for (let c = 0; c < columns; c++) for (let r = 0; r < rows; r++) take(from.at(r, c))
  else for (let r = 0; r < rows; r++) for (let c = 0; c < columns; c++) take(from.at(r, c))
  return found.length === 0 ? failures.calculation : found
}

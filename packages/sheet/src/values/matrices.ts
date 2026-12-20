import type { ErrorValue } from '../model/cell.ts'
import type { Desk } from './desk.ts'
import { largest } from '../model/extremes.ts'
import { failures, isFailure, type Block } from './value.ts'

export type Matrix = readonly (readonly number[])[]
const mostCells = 4_000_000
export function matrixIn(desk: Desk, from: Block): Matrix | ErrorValue {
  if (from.filled.rest === null && (from.filled.rows < from.rows || from.filled.columns < from.columns)) return failures.value
  if (from.rows * from.columns > mostCells) return desk.onlyExcelKnows()
  const rows: (readonly number[])[] = []
  for (let r = 0; r < from.rows; r++) {
    const row: number[] = []
    for (let c = 0; c < from.columns; c++) { const value = from.at(r, c); if (isFailure(value)) return value; if (typeof value !== 'number') return failures.value; row.push(value) }
    rows.push(row)
  }
  return rows
}
export function multiplied(desk: Desk, a: Matrix, b: Matrix): readonly number[] {
  const found: number[] = [], columns = b[0]?.length ?? 0
  desk.spend(a.length * b.length * columns / 8)
  for (const row of a) for (let c = 0; c < columns; c++) { let sum = 0; for (const [k, x] of row.entries()) sum += x * (b[k]?.[c] ?? 0); found.push(sum) }
  return found
}
function pivotRow(rows: Matrix, column: number): number {
  let pivot = column
  for (let r = column + 1; r < rows.length; r++) if (Math.abs(rows[r]?.[column] ?? 0) > Math.abs(rows[pivot]?.[column] ?? 0)) pivot = r
  return pivot
}
export function determinant(desk: Desk, from: Matrix): number {
  const size = from.length
  desk.spend(size * size * size / 3)
  const rows = from.map((row) => [...row]), small: number[] = [], large: number[] = []
  let result = 1
  for (let c = 0; c < size; c++) {
    const pivot = pivotRow(rows, c), chosen = rows[pivot], other = rows[c], top = chosen?.[c] ?? 0
    if (chosen === undefined || other === undefined || top === 0) return 0
    if (pivot !== c) {
      rows[pivot] = other
      rows[c] = chosen
      result = -result
    }
    if (Math.abs(top) < 1) small.push(top)
    else large.push(top)
    for (let r = c + 1; r < size; r++) {
      const row = rows[r]
      if (row === undefined) continue
      const factor = (row[c] ?? 0) / top
      if (factor === 0) continue
      for (let j = c + 1; j < size; j++) row[j] = (row[j] ?? 0) - factor * (chosen[j] ?? 0)
    }
  }
  while (small.length + large.length > 0) {
    const next = Math.abs(result) < 1 ? large.pop() ?? small.pop() : small.pop() ?? large.pop()
    result *= next ?? 1
  }
  return result
}
const hopeless = 1e-14
export function inverted(desk: Desk, from: Matrix): readonly number[] | 'none' | 'unsure' {
  desk.spend(from.length * from.length * from.length / 2)
  const size = from.length, rows = from.map((row, r) => [...row, ...Array.from({ length: size }, (_, c) => (r === c ? 1 : 0))]), scale = largest(from.map((row) => largest(row.map(Math.abs), 0)), 0)
  for (let c = 0; c < size; c++) {
    const pivot = pivotRow(rows, c)
    const chosen = rows[pivot], other = rows[c], top = chosen?.[c] ?? 0
    if (chosen === undefined || other === undefined || top === 0) return 'none'
    if (Math.abs(top) < hopeless * scale) return 'unsure'
    rows[pivot] = other
    rows[c] = chosen.map((x) => x / top)
    for (let r = 0; r < size; r++) {
      const by = r === c ? 0 : rows[r]?.[c] ?? 0
      if (by !== 0) rows[r] = (rows[r] ?? []).map((x, i) => x - by * (rows[c]?.[i] ?? 0))
    }
  }
  return rows.flatMap((row) => row.slice(size))
}

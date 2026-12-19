import type { Scalar } from '../model/cell.ts'
import { mostColumns, mostRows } from '../model/ids.ts'
import { made } from './block-parts.ts'
import type { Desk } from './desk.ts'
import { toNumber } from './reading.ts'
import { failures, type Block } from './value.ts'

type Axis = 'rows' | 'columns'
export function selected(desk: Desk, axis: Axis, from: Block, indices: readonly Block[]) {
  const positions: number[] = [], limit = axis === 'rows' ? mostRows : mostColumns
  for (const vector of indices) {
    if (vector.rows > 1 && vector.columns > 1) return failures.value
    if (positions.length + vector.rows * vector.columns > limit) return failures.number
    for (let i = 0; i < vector.rows * vector.columns; i++) {
      const number = toNumber(vector.rows === 1 ? vector.at(0, i) : vector.at(i, 0), desk.date1904)
      if (typeof number !== 'number') return number
      const at = Math.trunc(number)
      if (at === 0 || Math.abs(at) > from[axis]) return failures.value
      positions.push(at < 0 ? from[axis] + at : at - 1)
    }
  }
  return axis === 'rows'
    ? made(desk, positions.length, from.columns, (r, c) => from.at(positions[r] ?? 0, c) ?? 0)
    : made(desk, from.rows, positions.length, (r, c) => from.at(r, positions[c] ?? 0) ?? 0)
}

export function wrapped(desk: Desk, axis: Axis, vector: Block, count: number, padding: Scalar = failures.missing) {
  if (vector.rows > 1 && vector.columns > 1) return failures.value
  if (count < 1) return failures.number
  const length = vector.rows * vector.columns, width = Math.min(Math.trunc(count), length), height = Math.ceil(length / width)
  const rows = axis === 'rows' ? height : width, columns = axis === 'rows' ? width : height
  if (columns > mostColumns || rows > mostRows) return failures.number
  return made(desk, rows, columns, (r, c) => {
    const i = axis === 'rows' ? r * columns + c : c * rows + r
    if (i >= length) return padding
    return (vector.rows === 1 ? vector.at(0, i) : vector.at(i, 0)) ?? 0
  })
}

import type { Scalar } from '../model/cell.ts'
import type { Desk } from './desk.ts'
import { Block, Range, Several, type Value } from './value.ts'

export function eachOrFirst(desk: Desk, value: Value, change: (value: Scalar) => Scalar): Value {
  if (value instanceof Several) { const [first] = value.ranges; return first === undefined ? null : change(desk.read(first, 0, 0)) }
  if (value instanceof Range) return change(desk.read(value, 0, 0))
  if (!(value instanceof Block)) return change(desk.one(value))
  const { rows, columns, values, rest } = value.filled
  return new Block(value.rows, value.columns, values.map(change), { rows, columns, rest: change(rest) })
}

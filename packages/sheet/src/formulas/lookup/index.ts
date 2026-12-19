import { defineFunction } from '../../values/define-function.ts'
import { Block, Range, Several, failed, failures } from '../../values/value.ts'

export const index = defineFunction({
  name: 'INDEX', takes: ['arrays', 'number?', 'number?', 'number?'], gives: 'range', errors: 'passed',
  calculate: (desk, from, first = 0, second, area = 1) => {
    const source = from instanceof Several ? from.ranges[Math.trunc(area) - 1] : from
    if (source === undefined || Math.trunc(area) < 1 || !(from instanceof Several) && Math.trunc(area) > 1) return failures.reference
    if (failed(source)) return source
    const within = source instanceof Range ? source : desk.block(source), one = Math.trunc(first), flat = second === undefined && within.rows === 1
    if (second === undefined && within instanceof Range && within.rows > 1 && within.columns > 1) return failures.reference
    const row = flat ? 1 : one, column = flat ? one : second === undefined ? (within.columns === 1 ? 1 : 0) : Math.trunc(second)
    if (row < 0 || column < 0) return failures.value
    if (row > within.rows || column > within.columns) return failures.reference
    const rows = row === 0 ? within.rows : 1, columns = column === 0 ? within.columns : 1, down = Math.max(row - 1, 0), right = Math.max(column - 1, 0)
    if (within instanceof Range) return new Range(within.sheet, within.fromRow + down, within.fromColumn + right, within.fromRow + down + rows - 1, within.fromColumn + right + columns - 1)
    if (rows === 1 && columns === 1) return within.at(down, right)
    return new Block(rows, columns, Array.from({ length: rows * columns }, (_, i) => within.at(down + Math.floor(i / columns), right + i % columns)))
  },
})

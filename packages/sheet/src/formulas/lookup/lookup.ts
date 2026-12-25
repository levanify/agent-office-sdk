import { defineFunction } from '../../values/define-function.ts'
import { columnOf, findNearest, lineOf, rowOf } from '../../values/finding.ts'
import { Block, Range, failed, failures, type Value } from '../../values/value.ts'

const isTable = (from: Value) => from instanceof Range || from instanceof Block
export const lookup = defineFunction({
  name: 'LOOKUP',
  takes: ['value', 'arrays', 'arrays?'],
  errors: 'swallowed',
  calculate: (desk, wanted, among, results) => {
    const from = isTable(among) ? among : failed(among) ? among : desk.block(among)
    if (!isTable(from)) return from
    if (results === undefined) {
      const wide = from.columns > from.rows,
        found = findNearest(desk, wide ? rowOf(desk, from, 0) : columnOf(desk, from, 0), wanted, 'up')
      return typeof found !== 'number'
        ? found
        : wide
          ? rowOf(desk, from, from.rows - 1).at(found)
          : columnOf(desk, from, from.columns - 1).at(found)
    }
    if (failed(results)) return results
    const into = isTable(results) ? results : desk.block(results)
    if ((from.rows > 1 && from.columns > 1) || (into.rows > 1 && into.columns > 1)) return failures.missing
    const found = findNearest(desk, lineOf(desk, from), wanted, 'up')
    if (typeof found !== 'number') return found
    const across = into.rows === 1 && (into.columns > 1 || from.columns > 1),
      down = across ? 0 : found,
      right = across ? found : 0
    if (into instanceof Block) return down < into.rows && right < into.columns ? into.at(down, right) : failures.missing
    return desk.range(
      into.sheet,
      into.fromRow + down,
      into.fromColumn + right,
      into.fromRow + down,
      into.fromColumn + right,
    )
  },
})

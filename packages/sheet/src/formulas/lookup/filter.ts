import { columnsOf, rowsOf } from '../../values/block-parts.ts'
import { defineFunction } from '../../values/define-function.ts'
import { toTruth } from '../../values/reading.ts'
import { LeftOut, failures, type Block } from '../../values/value.ts'

export const filter = defineFunction({
  name: 'FILTER', takes: ['array', 'array', 'later?'], gives: 'block', errors: 'swallowed',
  calculate: (_, from, include, instead) => {
    const rows = include.rows === from.rows && include.columns === 1, columns = include.columns === from.columns && include.rows === 1
    if (!rows && !columns) return failures.value
    const length = rows ? from.rows : from.columns, filled = Math.min(length, rows ? Math.max(from.filled.rows, include.filled.rows) : Math.max(from.filled.columns, include.filled.columns)), chosen: number[] = []
    const wanted = (of: Block, at: number): ReturnType<typeof toTruth> => toTruth(rows ? of.at(at, 0) : of.at(0, at))
    for (let i = 0; i < filled; i++) {
      const truth = wanted(include, i)
      if (typeof truth !== 'boolean') return truth
      if (truth) chosen.push(i)
    }
    const others = length > filled ? wanted(include, filled) : false
    if (typeof others !== 'boolean') return others
    const more = others ? length - filled : 0
    if (chosen.length + more > 0) return rows ? rowsOf(from, chosen, more) : columnsOf(from, chosen, more)
    const other = instead?.() ?? failures.calculation
    return other instanceof LeftOut ? failures.calculation : other
  },
})

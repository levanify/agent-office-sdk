import { lower } from '@office/draw'
import type { Scalar } from '../../model/cell.ts'
import { columnsOf, rowsOf } from '../../values/block-parts.ts'
import { defineFunction } from '../../values/define-function.ts'
import { failures } from '../../values/value.ts'

const mark = (value: Scalar): Scalar | readonly string[] => typeof value === 'string' ? [lower(value)] : value
export const unique = defineFunction({
  name: 'UNIQUE', takes: ['array', 'truth?', 'truth?'], gives: 'block', errors: 'swallowed',
  calculate: (_, from, across = false, once = false) => {
    const { filled } = from, count = across ? filled.columns : filled.rows, other = across ? filled.rows : filled.columns, all = across ? from.columns : from.rows, seen = new Map<string, { readonly first: number; readonly more: boolean }>()
    for (let i = 0; i < Math.min(all, count + 2); i++) {
      const key = JSON.stringify(Array.from({ length: other }, (_, j) => mark(across ? from.at(j, i) : from.at(i, j)))), before = seen.get(key)
      seen.set(key, { first: before?.first ?? i, more: before !== undefined })
    }
    const chosen = [...seen.values()].filter((s) => !once || !s.more).map((s) => s.first)
    return chosen.length === 0 ? failures.calculation : across ? columnsOf(from, chosen) : rowsOf(from, chosen)
  },
})

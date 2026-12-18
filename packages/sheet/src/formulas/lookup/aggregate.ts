import type { Scalar } from '../../model/cell.ts'
import { spelledOut } from '../../values/block-parts.ts'
import { countedIn, rangesOf } from '../../values/counted-cells.ts'
import { defineFunction } from '../../values/define-function.ts'
import { toNumber } from '../../values/reading.ts'
import { placeOf, summaryOf } from '../../values/summaries.ts'
import { Block, Range, Several, failed, failures, isFailure } from '../../values/value.ts'

export const aggregate = defineFunction({
  name: 'AGGREGATE', takes: ['number', 'number', 'arrays*'], least: 3, gives: 'range', errors: 'swallowed', asks: ['rows shown'],
  calculate: (desk, code, option, inputs) => {
    const which = Math.trunc(code), how = Math.trunc(option), out = { totals: how < 4, hidden: how % 2 === 1, filtered: 'nobody knows', errors: how % 4 > 1 } as const
    if (which < 1 || which > 19 || how < 0 || how > 7) return failures.value
    if (which < 14) { const ranges = rangesOf(inputs); return 'error' in ranges ? ranges : summaryOf(which, countedIn(desk, ranges, out)) }
    const [among, place] = inputs
    if (among === undefined || place === undefined || inputs.length > 2) return failures.value
    if (failed(among)) return among
    const values = among instanceof Range || among instanceof Several ? countedIn(desk, among instanceof Range ? [among] : among.ranges, out) : spelledOut(desk, desk.block(among)).filled.values.filter((v) => !(out.errors && isFailure(v)))
    const at = desk.block(place), { rows, columns, rest } = at.filled, found = (given: Scalar): Scalar => { const k = toNumber(given, desk.date1904); return typeof k === 'number' ? placeOf(which, values, k) : k }
    return at.rows * at.columns === 1 ? found(at.at(0, 0)) : new Block(at.rows, at.columns, at.filled.values.map(found), { rows, columns, rest: found(rest) })
  },
})

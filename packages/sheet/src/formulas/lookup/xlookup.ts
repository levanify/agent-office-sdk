import { part } from '../../values/block-parts.ts'
import { defineFunction } from '../../values/define-function.ts'
import { search, searched } from '../../values/searching.ts'
import { Block, LeftOut, Range, codeOf, failed, failures, isFailure } from '../../values/value.ts'

export const xlookup = defineFunction({
  name: 'XLOOKUP', takes: ['value', 'arrays', 'arrays', 'later?', 'number??', 'number??'], gives: 'block', errors: 'swallowed',
  needsExcel: ([, , , , matching]) => matching === 3,
  calculate: (desk, wanted, among, results, instead, matching = 0, searching = 1) => {
    const from = searched(desk, among)
    if ('error' in from) return from
    if (failed(results)) return results
    const into = results instanceof Range || results instanceof Block ? results : desk.block(results), across = from.rows === 1 && (from.columns > 1 || into.rows !== 1)
    if (across ? into.columns !== from.columns : into.rows !== from.rows) return failures.value
    const found = search(desk, from, wanted, matching, searching)
    if (typeof found === 'number') return across ? part(into, 0, found, into.rows, 1) : part(into, found, 0, 1, into.columns)
    if (codeOf(found) !== '#N/A' || isFailure(wanted)) return found
    const other = instead?.() ?? found
    return other instanceof LeftOut ? found : other
  },
})

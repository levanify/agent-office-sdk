import * as Result from 'effect/Result'
import * as Schema from 'effect/Schema'
import { readAs } from './read-as.ts'
import { giving } from './action.ts'
import { localCell } from './sheet-address.ts'

const cell = /^\$?[A-Z]{1,3}\$?[1-9]\d{0,6}$/
const column = /^\$?[A-Z]{1,3}$/
const row = /^\$?[1-9]\d{0,6}$/
function direct(address: string): boolean {
  const [first, last, ...rest] = address.split(':')
  if (first === undefined || rest.length > 0) return false
  const bounded = (text: string) => Result.isSuccess(readAs(localCell, text.replaceAll('$', '')))
  if (last === undefined) return cell.test(first) && bounded(first)
  if (column.test(first) && column.test(last)) return bounded(first + '1') && bounded(last + '1')
  if (row.test(first) && row.test(last)) return bounded('A' + first) && bounded('A' + last)
  return cell.test(first) && cell.test(last) && bounded(first) && bounded(last)
}
const sheet = Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(31))
const label = Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(300))
export const namedFunction = Schema.optional(
  giving({
    name: label,
    parameters: Schema.Array(label).check(Schema.isMaxLength(254)),
    sheet: Schema.optional(sheet),
    parts: Schema.Array(
      Schema.Union([
        Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(8000)),
        giving({ sheet, address: Schema.String.check(Schema.isMaxLength(25), Schema.makeFilter(direct)) }),
      ]),
    ).check(Schema.isMinLength(1), Schema.isMaxLength(8000)),
  }),
).annotate({
  description:
    'Portable named LAMBDA. Map each reference and optional local scope to a destination sheet. Join parts after = and use setName with onConflict refuse unless replacement is intended.',
})

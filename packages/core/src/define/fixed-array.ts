import * as Result from 'effect/Result'
import * as Schema from 'effect/Schema'
import { readAs } from './read-as.ts'
import { giving } from './action.ts'
import { localCell } from './sheet-address.ts'

const lettersOf = (cell: string): string => /^[A-Z]*/.exec(cell)?.[0] ?? ''
function fromOrigin({ origin, range }: { readonly origin: string; readonly range: string }): boolean {
  if (range === origin) return true
  const [first, last, ...extra] = range.split(':')
  if (first !== origin || last === undefined || extra.length !== 0 || Result.isFailure(readAs(localCell, last)))
    return false
  const left = lettersOf(origin),
    right = lettersOf(last)
  return (
    (left.length < right.length || (left.length === right.length && left <= right)) &&
    Number(origin.slice(left.length)) <= Number(last.slice(right.length))
  )
}
export const fixedArray = Schema.optional(
  giving({ origin: localCell, range: Schema.String.check(Schema.isMaxLength(21)) }).check(
    Schema.makeFilter(fromOrigin),
  ),
).annotate({
  description: 'Entire fixed formula range and top-left cell on this sheet. Replace or clear the whole range together.',
})

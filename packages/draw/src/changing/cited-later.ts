import type { RawEdit } from '@office/core'
import { Result, Schema } from 'effect'
import { giving, readAs } from '@office/core'
import type { Link } from '../model/margin.ts'

const addressesStay: ReadonlySet<string> = new Set([
  'setCells',
  'fillCells',
  'copyCells',
  'clearCells',
  'replaceText',
  'goalSeek',
  'setStyle',
  'setNote',
  'setText',
  'setTextStyle',
  'setTableCells',
  'citeSource',
  'linkTo',
  'updateLinks',
  'addComment',
])
const placesMove = ({ edit, text }: RawEdit): boolean =>
  !addressesStay.has(edit) || (edit === 'setText' && typeof text === 'string' && text.includes('\n'))
const citing: ReadonlySet<string> = new Set(['citeSource', 'linkTo'])
const Cites = Schema.Struct({
  at: Schema.String,
  part: Schema.optional(giving({ find: Schema.optional(Schema.String) })),
})
const quoted = /["“](?<=^[^"“]*["“])(.+)["”]$/s
export function citedLater(
  later: readonly RawEdit[] = [],
  stillLinked: readonly Pick<Link, 'shown'>[] = [],
): readonly string[] {
  const moves = later.findIndex(placesMove)
  return (moves < 0 ? later : later.slice(0, moves)).flatMap((edit) => {
    const said = citing.has(edit.edit) ? readAs(Cites, edit) : undefined
    if (said === undefined || Result.isFailure(said)) return []
    const words = said.success.part?.find ?? quoted.exec(said.success.at)?.[1]
    return words !== undefined && stillLinked.some((l) => l.shown.includes(words)) ? [] : [said.success.at]
  })
}
export const linksAgain =
  'This would remove a linked number. Name where the new number comes from in the same call, with linkTo or citeSource behind this edit, or send "linksMayGo": true if the link may go'
export function eachCitedAgain<Lost, Cite>(
  lost: readonly Lost[],
  cites: readonly Cite[],
  standsIn: (lost: Lost, cite: Cite) => boolean,
): boolean {
  const left = [...cites]
  return lost.every((one) => {
    const at = left.findIndex((cite) => standsIn(one, cite))
    if (at >= 0) left.splice(at, 1)
    return at >= 0
  })
}

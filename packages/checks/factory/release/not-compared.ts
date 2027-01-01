import { Schema } from 'effect'
import { taking, calendarDate } from '@office/core'
import type { Missing } from './compared-under.ts'

const candidates: ReadonlySet<string> = new Set([
  'SH-51',
  'SH-52',
  'SH-53',
  'SH-54',
  'SH-56',
  'SH-70',
  'SH-72',
  'SH-77',
  'DO-65',
  'SL-54',
  'SL-60',
])
const named = taking({ id: Schema.String, why: Schema.Trim.check(Schema.isMinLength(1)), accepted: calendarDate })
export type Accepted = typeof named.Type
export const readAccepted = (text: string): readonly Accepted[] =>
  Schema.decodeUnknownSync(Schema.Array(named))(JSON.parse(text))
interface Seen {
  readonly missing: readonly Missing[]
  readonly compared: ReadonlySet<string>
}
function problemOf({ id }: Accepted, isFirst: boolean, { missing, compared }: Seen): string | undefined {
  if (!candidates.has(id)) return `${id} may not be released without a comparison with Office`
  if (!isFirst) return `${id} stands twice in the list of the owner`
  if (compared.has(id)) return `${id} was compared with Office, so it needs no word of the owner`
  return missing.some((one) => one.id === id && one.proof === 'office')
    ? undefined
    : `${id} is not missing in Office, so it needs no word of the owner`
}
export function acceptedWithout(list: readonly Accepted[], seen: Seen) {
  const accepted: Accepted[] = [],
    errors: string[] = []
  for (const [at, one] of list.entries()) {
    const problem = problemOf(one, list.findIndex(({ id }) => id === one.id) === at, seen)
    if (problem === undefined) accepted.push(one)
    else errors.push(problem)
  }
  const isAccepted = ({ id, proof }: Missing): boolean => proof === 'office' && accepted.some((one) => one.id === id)
  return { accepted, errors, missing: seen.missing.filter((one) => !isAccepted(one)) }
}

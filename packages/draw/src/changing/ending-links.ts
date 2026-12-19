import { type Context, isRefusal, type OldNumber, type Refusal, refuse, UserText } from '@office/core'
import { z } from 'zod'
import { SourceId, type HasMargin, type Link, type Source } from '../model/margin.ts'
import { newestOf, saysTheSame } from './following.ts'
import { At, linksAt, signed, type Signed } from './margin-asks.ts'

export const EndInput = z.strictObject({
  at: At.describe('The place of the linked number, or the ID of the link. A chart keeps the numbers that it shows'),
  oldIsFine: z.boolean().optional().describe('Say true only when a person agreed to keep a number that is out of date or may be old'),
})
export const endReasons = ['missing_number', 'unconfirmed'] as const
export interface EndedLinks { readonly links: readonly Link[]; readonly unconfirmed: readonly Link[] }

export function endedLinks(file: HasMargin, { at, oldIsFine }: z.infer<typeof EndInput>, context: Pick<Context, 'linked' | 'letStand'>): EndedLinks | Refusal<'deleted' | 'missing_number' | 'unconfirmed'> {
  const links = linksAt(file, at), unconfirmed: Link[] = []
  if (links.length === 0) return refuse('deleted', `There is no linked number at ${at}`)
  for (const link of links) {
    const now = newestOf(context, link), isGone = link.state === 'gone' || now === 'gone' || now?.rows[0]?.[0]?.kind === 'missing'
    if (link.kind !== 'embeds' && (link.value === null || isGone)) return refuse('missing_number', `The number at ${file.addressOf(link.at) ?? at} is missing in its source. Type a number in its place, or remove the text as well`)
    if (link.state !== 'current' || now === 'gone' || now?.old === true || now !== undefined && !saysTheSame(link.mark, now.mark)) unconfirmed.push(link)
  }
  const old = unconfirmed.map((link): OldNumber => ({ place: file.addressOf(link.at) ?? at, value: link.shown })), [first] = old
  if (first !== undefined && oldIsFine !== true) return refuse('unconfirmed', `The number at ${first.place} is out of date or may be old. Update the link first, or ask a person and then add "oldIsFine": true`, undefined, old)
  for (const one of old) context.letStand?.(one)
  return { links, unconfirmed }
}
type Signing = Pick<Context, 'author' | 'authorName' | 'now' | 'ids'>
export function signedNote(context: Signing, at: Source['at'], says: (who: Signed) => string): Source | undefined {
  const who = signed(context)
  return isRefusal(who) ? undefined : { id: SourceId.parse(`o_${context.ids.next()}`), at, note: UserText.parse(says(who)), by: who.by, when: who.when }
}
export const typedFromOld = (context: Signing, at: Source['at']): Source | undefined => signedNote(context, at, () => 'Typed from an unconfirmed result')

import { taking, type Context, isRefusal, type OldNumber, type Refusal, refuse, UserText } from '@office/core'
import { Schema } from 'effect'
import { SourceId, type HasMargin, type Link, type Source } from '../model/margin.ts'
import { newestOf, saysTheSame } from './following.ts'
import { At, linksAt, signed, type Signed } from './margin-asks.ts'

export const EndInput = taking({
  at: At.annotate({ description: 'Link ID or linked number location. Charts keep displayed numbers.' }),
  oldIsFine: Schema.optional(
    Schema.Boolean.annotate({ description: 'True requires user consent to retain stale or possibly stale numbers.' }),
  ),
})
export const endReasons = ['missing_number', 'unconfirmed'] as const
export interface EndedLinks {
  readonly links: readonly Link[]
  readonly unconfirmed: readonly Link[]
}

export function endedLinks(
  file: HasMargin,
  { at, oldIsFine }: typeof EndInput.Type,
  context: Pick<Context, 'linked' | 'letStand'>,
): EndedLinks | Refusal<'deleted' | 'missing_number' | 'unconfirmed'> {
  const links = linksAt(file, at),
    unconfirmed: Link[] = []
  if (links.length === 0) return refuse('deleted', `There is no linked number at ${at}`)
  for (const link of links) {
    const now = newestOf(context, link),
      isGone = link.state === 'gone' || now === 'gone' || now?.rows[0]?.[0]?.kind === 'missing'
    if (link.kind !== 'embeds' && (link.value === null || isGone))
      return refuse(
        'missing_number',
        `The number at ${file.addressOf(link.at) ?? at} is missing in its source. Type a number in its place, or remove the text as well`,
      )
    if (
      link.state !== 'current' ||
      now === 'gone' ||
      now?.old === true ||
      (now !== undefined && !saysTheSame(link.mark, now.mark))
    )
      unconfirmed.push(link)
  }
  const old = unconfirmed.map((link): OldNumber => ({ place: file.addressOf(link.at) ?? at, value: link.shown })),
    [first] = old
  if (first !== undefined && oldIsFine !== true)
    return refuse(
      'unconfirmed',
      `The number at ${first.place} is out of date or may be old. Update the link first, or ask a person and then add "oldIsFine": true`,
      undefined,
      old,
    )
  for (const one of old) context.letStand?.(one)
  return { links, unconfirmed }
}
type Signing = Pick<Context, 'author' | 'authorName' | 'now' | 'ids'>
export function signedNote(context: Signing, at: Source['at'], says: (who: Signed) => string): Source | undefined {
  const who = signed(context)
  return isRefusal(who)
    ? undefined
    : {
        id: Schema.decodeUnknownSync(SourceId)(`o_${context.ids.next()}`),
        at,
        note: Schema.decodeUnknownSync(UserText)(says(who)),
        by: who.by,
        when: who.when,
      }
}
export const typedFromOld = (context: Signing, at: Source['at']): Source | undefined =>
  signedNote(context, at, () => 'Typed from an unconfirmed result')

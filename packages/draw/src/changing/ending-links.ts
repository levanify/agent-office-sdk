import { isRefusal, refuse, UserText, type Context, type Refusal } from '@office/core'
import { z } from 'zod'
import { SourceId, type HasMargin, type Link, type Source } from '../model/margin.ts'
import { sourceOfLink } from './linking.ts'
import { At, linksAt, signed } from './margin-asks.ts'

export const EndInput = z.strictObject({
  at: At.describe('The place of the linked number, or the ID of the link. A chart keeps the numbers that it shows'),
  oldIsFine: z.boolean().optional().describe('Say true only when a person agreed to keep a number that is out of date or may be old'),
})
export const endReasons = ['missing_number', 'unconfirmed'] as const
export interface EndedLinks { readonly links: readonly Link[]; readonly unconfirmed: readonly Link[] }

export function endedLinks(file: HasMargin, { at, oldIsFine }: z.infer<typeof EndInput>, context: Pick<Context, 'linked'>): EndedLinks | Refusal<'invalid' | 'missing_number' | 'unconfirmed'> {
  const links = linksAt(file, at), unconfirmed: Link[] = []
  if (links.length === 0) return refuse('invalid', `There is no linked number at ${at}`)
  for (const link of links.filter((l) => l.kind !== 'embeds')) {
    const now = context.linked(link.artifact, sourceOfLink(link)), value = now?.rows[0]?.[0]
    if (link.value === null || link.state === 'gone' || value?.kind === 'missing') return refuse('missing_number', `The number at ${file.addressOf(link.at) ?? at} is missing in its source. Type a number in its place, or remove the text as well`)
    if (link.state !== 'current' || now?.old === true || (now !== undefined && now.mark !== link.mark)) unconfirmed.push(link)
  }
  const [first] = unconfirmed
  if (first !== undefined && oldIsFine !== true) return refuse('unconfirmed', `The number at ${file.addressOf(first.at) ?? at} is out of date or may be old. Update the link first, or ask a person and then add "oldIsFine": true`)
  return { links, unconfirmed }
}
export function typedFromOld(context: Pick<Context, 'author' | 'authorName' | 'now' | 'ids'>, at: Source['at']): Source | undefined {
  const who = signed(context)
  return isRefusal(who) ? undefined : { id: SourceId.parse(`o_${context.ids.next()}`), at, note: UserText.parse('Typed from an unconfirmed result'), by: who.by, when: who.when }
}

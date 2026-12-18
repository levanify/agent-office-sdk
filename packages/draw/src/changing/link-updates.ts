import { isRefusal, listOf, record, refuse, type Context, type Refusal } from '@office/core'
import { z } from 'zod'
import { Link, type HasMargin } from '../model/margin.ts'
import { linkFrom } from './linking.ts'
import { At, linksAt } from './margin-asks.ts'

export const sourceOfLink = (link: Pick<Link, 'mark' | 'address'>): string => { const [place, print] = link.mark.split('|'); return print === undefined || place === undefined || place === '' ? link.address : place }
export const UpdateInput = z.strictObject({
  links: z.union([z.literal('all'), z.array(At).min(1).max(500)]).describe('Places or IDs of links, or all. With all, those whose source you may not open stay as they are'),
  oldIsFine: z.boolean().optional().describe('Say true only when a person agreed to take numbers that are out of date or may be old'),
})
export const UpdatedLinks = record({ links: listOf(Link) })
export type UpdatedLinks = z.infer<typeof UpdatedLinks>
export const updateReasons = ['deleted', 'missing_number', 'unconfirmed'] as const
export function updatedLinks(file: HasMargin, { links, oldIsFine }: z.infer<typeof UpdateInput>, context: Pick<Context, 'linked' | 'author'>): UpdatedLinks | Refusal<'deleted' | 'missing_number' | 'unconfirmed' | 'invalid'> {
  const named = links === 'all' ? file.margin.links : links.flatMap((at) => linksAt(file, at)), lost = links === 'all' ? undefined : links.find((at) => linksAt(file, at).length === 0), next: Link[] = []
  if (lost !== undefined) return refuse('deleted', `There is no linked number at ${lost}`)
  const charted = links === 'all' ? undefined : named.find((l) => l.kind === 'embeds')
  if (charted !== undefined) return refuse('missing_number', `${charted.address} feeds a chart. Use setChartData to read its numbers again`)
  for (const link of new Set(named)) {
    if (link.kind === 'embeds') continue
    if (links === 'all' && context.linked(link.artifact, sourceOfLink(link)) === undefined) continue
    const { format, ...old } = link, made = linkFrom(context, { ...old, address: sourceOfLink(link), oldIsFine, ...(format === undefined ? {} : { format }) })
    if (isRefusal(made)) return made
    next.push({ ...made, kind: link.kind })
  }
  return next.length === 0 ? refuse('missing_number', 'There is no linked number here whose source you can open') : { links: next }
}

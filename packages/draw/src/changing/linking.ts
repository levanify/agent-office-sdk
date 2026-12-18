import { Amount, ArtifactId, PersonId, refuse, UserText, type Context, type LinkedRange, type LinkedValue, type Refusal } from '@office/core'
import { z } from 'zod'
import { formatNumber } from '../locale/number-format.ts'
import { Link, LinkId, type LinkedAmount } from '../model/margin.ts'
import { At } from './margin-asks.ts'

export const LinkedNumber = z.strictObject({
  artifact: z.string().min(1).describe('The ID of the file that the number comes from'), address: z.string().min(1).max(2_000).describe('Where it is in that file, such as Model!C12'),
  format: z.string().max(255).optional().describe('An Excel number format, such as #,##0.0. Left out, it looks as it does in the source'),
  oldIsFine: z.boolean().optional().describe('Say true only when a person agreed to link a number that is out of date or may be old'),
}).describe('One cell of a spreadsheet. Its number is shown here and stays linked to it')
export type LinkedNumber = z.infer<typeof LinkedNumber>
export const LinkInput = z.strictObject({ at: At, ...LinkedNumber.shape })
export const linkReasons = ['deleted', 'missing_number', 'unconfirmed', 'unsupported'] as const
export type LinkReason = (typeof linkReasons)[number]
export interface LinkAsk { readonly id: LinkId; readonly at: UserText; readonly artifact: string; readonly address: string; readonly format?: string | undefined; readonly oldIsFine?: boolean | undefined }
export const sourceOfLink = (link: Pick<Link, 'mark' | 'address'>): string => { const [place, print] = link.mark.split('|'); return print === undefined || place === undefined || place === '' ? link.address : place }
export const newLink = (ids: Context['ids']): LinkId => LinkId.parse(`l_${ids.next()}`)
const amountOf = (value: LinkedValue): z.infer<typeof LinkedAmount> => (value.kind === 'number' ? value.number : value.kind === 'text' ? value.text : null)

export function sourceOf({ linked }: Pick<Context, 'linked'>, artifact: string, address: string): LinkedRange | Refusal<'missing_number'> {
  return linked(artifact, address) ?? refuse('missing_number', `We cannot read ${address} in ${artifact}. It is not there, or you may not open that file`)
}
export function linkFrom(context: Pick<Context, 'linked' | 'author'>, { id, at, artifact, address, format, oldIsFine }: LinkAsk): Link | Refusal<'missing_number' | 'unconfirmed' | 'invalid'> {
  const range = sourceOf(context, artifact, address)
  if ('refused' in range) return range
  const value = range.rows[0]?.[0], shown = range.shown[0]?.[0] ?? '', file = ArtifactId.safeParse(artifact)
  if (!file.success) return refuse('invalid', `${artifact} is not the ID of a file`)
  if (range.rows.length !== 1 || range.rows[0]?.length !== 1) return refuse('invalid', `${address} is more than one cell. Name one cell for each link`)
  if (value === undefined || value.kind === 'missing') return refuse('missing_number', `${address} has no result, so there is nothing to link. Calculate the source first`)
  if (range.old && oldIsFine !== true) return refuse('unconfirmed', `The result in ${address} may be old. Calculate the source again, or ask a person and then add "oldIsFine": true`)
  const text = value.kind === 'number' && format !== undefined ? formatNumber(value.number, format).text : shown, by = PersonId.safeParse(context.author)
  return Link.parse({
    id, at, kind: 'derived_from', artifact: file.data, address: UserText.parse(range.at ?? address), revision: Amount.parse(range.revision), mark: UserText.parse(range.mark), value: amountOf(value), shown: UserText.parse(text), state: 'current',
    ...(range.format === undefined ? {} : { format: UserText.parse(range.format) }), ...(format === undefined ? {} : { ownFormat: UserText.parse(format) }), ...(range.old && by.success ? { confirmedBy: by.data } : {}),
  })
}

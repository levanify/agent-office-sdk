import {
  taking,
  readAs,
  Amount,
  ArtifactId,
  type Context,
  type LinkedRange,
  type OldNumber,
  PersonId,
  type Refusal,
  refuse,
  UserText,
} from '@office/core'
import { Result, Schema } from 'effect'
import { formatNumber } from '../locale/number-format.ts'
import { Link, LinkId } from '../model/margin.ts'
import { amountOf } from './following.ts'
import { At } from './margin-asks.ts'

export const LinkedNumber = taking({
  artifact: Schema.String.check(Schema.isMinLength(1)).annotate({
    description: 'The ID of the file that the number comes from',
  }),
  address: Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(2_000)).annotate({
    description: 'Where it is in that file, such as Model!C12',
  }),
  format: Schema.optional(
    Schema.String.check(Schema.isMaxLength(255)).annotate({
      description: 'Excel format like #,##0.0. Omit to match the source.',
    }),
  ),
  oldIsFine: Schema.optional(
    Schema.Boolean.annotate({ description: 'True requires user consent to link stale or possibly stale numbers.' }),
  ),
}).annotate({ description: 'One cell of a spreadsheet. Its number is shown here and stays linked to it' })
export type LinkedNumber = typeof LinkedNumber.Type
export const LinkInput = taking({ at: At, ...LinkedNumber.fields })
export const linkReasons = ['deleted', 'missing_number', 'unconfirmed', 'unsupported'] as const
export type LinkReason = (typeof linkReasons)[number]
export interface LinkAsk {
  readonly id: LinkId
  readonly at: UserText
  readonly artifact: string
  readonly address: string
  readonly format?: string | undefined
  readonly oldIsFine?: boolean | undefined
}
export const newLink = (ids: Context['ids']): LinkId => Schema.decodeUnknownSync(LinkId)(`l_${ids.next()}`)

export function sourceOf(
  { linked }: Pick<Context, 'linked'>,
  artifact: string,
  address: string,
): LinkedRange | Refusal<'missing_number'> {
  const range = linked(artifact, address)
  return range === undefined || range === 'gone'
    ? refuse(
        'missing_number',
        `We cannot read ${address} in ${artifact}. It is not there, or you may not open that file`,
      )
    : range
}
export function linkFrom(
  context: Pick<Context, 'linked' | 'author' | 'letStand'>,
  { id, at, artifact, address, format, oldIsFine }: LinkAsk,
  found?: LinkedRange,
): Link | Refusal<'missing_number' | 'unconfirmed' | 'invalid'> {
  const range = found ?? sourceOf(context, artifact, address)
  if ('refused' in range) return range
  const value = range.rows[0]?.[0],
    shown = range.shown[0]?.[0] ?? '',
    file = readAs(ArtifactId, artifact)
  if (Result.isFailure(file)) return refuse('invalid', `${artifact} is not the ID of a file`)
  if (range.rows.length !== 1 || range.rows[0]?.length !== 1)
    return refuse('invalid', `${address} is more than one cell. Name one cell for each link`)
  if (value === undefined || value.kind === 'missing')
    return refuse('missing_number', `${address} has no result, so there is nothing to link. Calculate the source first`)
  const old: OldNumber = { place: range.at ?? address, value: shown, artifact }
  if (range.old && oldIsFine !== true)
    return refuse(
      'unconfirmed',
      `The result in ${address} may be old. Calculate the source again, or ask a person and then add "oldIsFine": true`,
      undefined,
      [old],
    )
  if (range.old) context.letStand?.(old)
  const text = value.kind === 'number' && format !== undefined ? formatNumber(value.number, format).text : shown,
    by = readAs(PersonId, context.author)
  return Schema.decodeUnknownSync(Link)({
    id,
    at,
    kind: 'derived_from',
    artifact: file.success,
    address: Schema.decodeUnknownSync(UserText)(range.at ?? address),
    revision: Schema.decodeUnknownSync(Amount)(range.revision),
    mark: Schema.decodeUnknownSync(UserText)(range.mark),
    value: amountOf(value),
    shown: Schema.decodeUnknownSync(UserText)(text),
    state: 'current',
    ...(range.format === undefined ? {} : { format: Schema.decodeUnknownSync(UserText)(range.format) }),
    ...(format === undefined ? {} : { ownFormat: Schema.decodeUnknownSync(UserText)(format) }),
    ...(range.old && Result.isSuccess(by) ? { confirmedBy: by.success } : {}),
  })
}

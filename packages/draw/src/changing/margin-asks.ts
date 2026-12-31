import { readAs, CommentId, Moment, PersonId, refuse, UserText, type Context, type Refusal } from '@office/core'
import { Result, Schema } from 'effect'
import type { Comment, HasMargin, Link } from '../model/margin.ts'

export const At = Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(2_000)).annotate({
  description: 'A place, as a reading of the file shows it: Revenue!C12, Slide 2/Title 1 or paragraph 3',
})
export const CommentSaid = Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(200)).annotate({
  description: 'The ID of the comment, as a reading shows it',
})
export const Words = Schema.Trim.check(Schema.isMinLength(1), Schema.isMaxLength(10_000))
export interface Signed {
  readonly by: PersonId
  readonly byName: UserText
  readonly when: Moment
}
export const signed = ({
  author,
  authorName,
  now,
}: Pick<Context, 'author' | 'authorName' | 'now'>): Signed | Refusal<'invalid'> => {
  const by = readAs(PersonId, author)
  return Result.isSuccess(by)
    ? {
        by: by.success,
        byName: Schema.decodeUnknownSync(UserText)(authorName ?? author),
        when: Schema.decodeUnknownSync(Moment)(now),
      }
    : refuse('invalid', 'Only a person who is signed in can do this')
}
export const noPlace = (at: string): Refusal<'deleted'> =>
  refuse('deleted', `There is no place ${at} in this file. Read the outline to see what there is`)
export function commentSaid({ margin }: Pick<HasMargin, 'margin'>, id: string): Comment | Refusal<'deleted'> {
  return (
    margin.comments.find((c) => c.id === id || c.replies.some((r) => r.id === id)) ??
    refuse('deleted', `There is no comment ${id}. Read the comments again`)
  )
}
export const commentThere = ({ margin }: Pick<HasMargin, 'margin'>, id: CommentId): Refusal<'deleted'> | undefined =>
  margin.comments.some((c) => c.id === id)
    ? undefined
    : refuse('deleted', 'This comment is not there any more. Read the comments again')
export const newComment = (ids: Context['ids']): CommentId => Schema.decodeUnknownSync(CommentId)(`m_${ids.next()}`)
export function linksAt(file: HasMargin, at: string): readonly Link[] {
  const anchor = file.anchorFor(at),
    inside = (place: string | undefined, whole: string): boolean =>
      place === whole || place?.startsWith(`${whole}/`) === true
  return file.margin.links.filter(
    (l) =>
      l.id === at ||
      inside(l.at, at) ||
      inside(file.addressOf(l.at)?.toLowerCase(), at.toLowerCase()) ||
      (anchor !== undefined && inside(l.at, anchor)),
  )
}
export const linksThere = (
  { margin }: Pick<HasMargin, 'margin'>,
  ids: readonly string[],
): Refusal<'deleted'> | undefined =>
  ids.every((id) => margin.links.some((l) => l.id === id))
    ? undefined
    : refuse('deleted', 'A linked number is not there any more. Read the file again')

import { CommentId, listOf, placeFrom, record, UserText, type NonEmpty, type Touch } from '@office/core'
import { Schema } from 'effect'
import { Comment, Link, LinkId, Source, SourceId, type HasMargin, type WritesMargin } from '../model/margin.ts'

export const MarginChange = record({
  comments: Schema.optional(listOf(record({ id: CommentId, to: Schema.NullOr(Comment) }))),
  links: Schema.optional(listOf(record({ id: LinkId, to: Schema.NullOr(Link) }))),
  sources: Schema.optional(listOf(record({ id: SourceId, to: Schema.NullOr(Source) }))),
  texts: Schema.optional(listOf(record({ at: UserText, text: UserText }))),
})
export type MarginChange = typeof MarginChange.Type
export const commentPlace = (id: string): ReturnType<typeof placeFrom> => placeFrom(`comments/${id}`)
export function marginTouches(
  { margin }: Pick<HasMargin, 'margin'>,
  { comments = [], links = [], sources = [], texts = [] }: MarginChange,
): NonEmpty<Touch> {
  const touches: Touch[] = comments.map((c) => ({
    writes: commentPlace(c.id),
    what: c.to === null ? 'existence' : 'content',
  }))
  for (const { id, to } of comments) {
    const at = to?.at
    if (at !== undefined && !margin.comments.some((c) => c.id === id))
      touches.push({ uses: placeFrom(at), what: 'existence' })
  }
  for (const { id, to } of links) {
    const at = to?.at ?? margin.links.find((l) => l.id === id)?.at
    if (at !== undefined) touches.push({ writes: placeFrom(at), what: 'content' })
  }
  for (const { id, to } of sources) {
    const at = to?.at ?? margin.sources.find((s) => s.id === id)?.at
    touches.push({ writes: placeFrom(`sources/${id}`), what: 'content' })
    if (at !== undefined) touches.push({ uses: placeFrom(at), what: 'content' })
  }
  for (const { at } of texts) touches.push({ writes: placeFrom(at), what: 'content' })
  const [first = { uses: placeFrom('comments'), what: 'existence' }, ...rest] = touches
  return [first, ...rest]
}
export function changeMargin(
  file: WritesMargin,
  { comments = [], links = [], sources = [], texts = [] }: MarginChange,
): MarginChange {
  const { margin } = file,
    before = [...texts].reverse().flatMap(({ at }) => {
      const text = file.textAt?.(at)
      return text === undefined ? [] : [{ at, text }]
    })
  const back = {
    comments: comments.map(({ id, to }) => {
      const at = margin.comments.find((c) => c.id === id)?.at
      return { id, to: margin.putComment(id, to === null ? undefined : { ...to, at: at ?? to.at }) ?? null }
    }),
    links: links.map(({ id, to }) => ({ id, to: margin.putLink(id, to ?? undefined) ?? null })),
    sources: sources.map(({ id, to }) => ({ id, to: margin.putSource(id, to ?? undefined) ?? null })),
  }
  for (const { at, text } of texts) file.showAt?.(at, text)
  return {
    ...(back.comments.length === 0 ? {} : { comments: back.comments }),
    ...(back.links.length === 0 ? {} : { links: back.links }),
    ...(back.sources.length === 0 ? {} : { sources: back.sources }),
    ...(before.length === 0 ? {} : { texts: before }),
  }
}

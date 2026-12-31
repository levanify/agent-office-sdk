import { Schema } from 'effect'
import {
  Amount,
  ArtifactId,
  CommentId,
  Moment,
  PersonId,
  UserText,
  lastingId,
  listOf,
  placeFrom,
  record,
  type LastingIdSchema,
  type Place,
} from '@office/core'

export const LinkId: LastingIdSchema<'LinkId', 'l_'> = lastingId('LinkId', 'l_')
export type LinkId = typeof LinkId.Type
export const SourceId: LastingIdSchema<'SourceId', 'o_'> = lastingId('SourceId', 'o_')
export type SourceId = typeof SourceId.Type

const Reply = record({ id: CommentId, by: PersonId, byName: UserText, when: Moment, text: UserText })
export const Comment = record({
  id: CommentId,
  at: UserText,
  by: PersonId,
  byName: UserText,
  when: Moment,
  text: UserText,
  open: Schema.Boolean,
  replies: listOf(Reply),
  from: Schema.optional(ArtifactId),
})
export type Comment = typeof Comment.Type

export const LinkedAmount = Schema.Union([Amount, UserText, Schema.Null])
export const LinkFeeds = record({
  part: Schema.Literals(['table', 'columns', 'labels', 'outer', 'name', 'values', 'x', 'y', 'size', 'texts', 'ids']),
  series: listOf(Amount),
  across: Schema.optional(Schema.Boolean),
  level: Schema.optional(Amount),
  names: Schema.optional(listOf(UserText)),
})
export type LinkFeeds = typeof LinkFeeds.Type
export const Link = record({
  id: LinkId,
  at: UserText,
  kind: Schema.Literals(['derived_from', 'embeds']),
  artifact: ArtifactId,
  address: UserText,
  revision: Amount,
  mark: UserText,
  value: LinkedAmount,
  shown: UserText,
  format: Schema.optional(UserText),
  ownFormat: Schema.optional(UserText),
  state: Schema.Literals(['current', 'changed', 'gone', 'not_checked_yet']),
  confirmedBy: Schema.optional(PersonId),
  feeds: Schema.optional(LinkFeeds),
})
export type Link = typeof Link.Type
export const Source = record({
  id: SourceId,
  at: UserText,
  upload: Schema.optional(UserText),
  web: Schema.optional(UserText),
  page: Schema.optional(Amount),
  quote: Schema.optional(UserText),
  note: Schema.optional(UserText),
  by: PersonId,
  when: Moment,
})
export type Source = typeof Source.Type

export const StoredMargin = record({ comments: listOf(Comment), links: listOf(Link), sources: listOf(Source) })
export type StoredMargin = typeof StoredMargin.Type

export interface MarginReader {
  readonly comments: readonly Comment[]
  readonly links: readonly Link[]
  readonly sources: readonly Source[]
}
export function whereItShows({ sources }: MarginReader, place: Place): Place {
  const at = sources.find((s) => place === `sources/${s.id}`)?.at
  return at === undefined ? place : placeFrom(at)
}
export const WordsThere = record({ text: UserText, nth: Amount, of: Amount })
export type WordsThere = typeof WordsThere.Type
export interface HasMargin {
  readonly margin: MarginReader
  readonly anchorFor: (address: string) => UserText | undefined
  readonly addressOf: (anchor: UserText) => string | undefined
  readonly commentAnchorFor?: (address: string) => UserText | undefined
  readonly whyNoComment?: (anchor: UserText) => string | undefined
  readonly wordsAt?: (anchor: UserText) => WordsThere | undefined
  readonly anchorNow?: (anchor: UserText, words: WordsThere | undefined) => UserText | undefined
  readonly textAt?: (anchor: UserText) => UserText | undefined
  readonly sourceWithout?: (source: Source, gone: UserText) => readonly Source[]
}
export interface WritesMargin extends HasMargin {
  readonly margin: Margin
  readonly showAt?: (anchor: UserText, text: UserText) => void
}

export class Margin implements MarginReader {
  #now: StoredMargin
  constructor(stored: StoredMargin = { comments: [], links: [], sources: [] }) {
    this.#now = {
      comments: [...stored.comments].sort(byId),
      links: [...stored.links].sort(byId),
      sources: [...stored.sources].sort(byId),
    }
  }
  get comments(): readonly Comment[] {
    return this.#now.comments
  }
  get links(): readonly Link[] {
    return this.#now.links
  }
  get sources(): readonly Source[] {
    return this.#now.sources
  }
  get stored(): StoredMargin {
    return this.#now
  }
  readonly putComment = (id: CommentId, next: Comment | undefined): Comment | undefined => {
    const before = this.#now.comments.find((x) => x.id === id)
    this.#now = { ...this.#now, comments: put(this.#now.comments, id, next) }
    return before
  }
  readonly putLink = (id: LinkId, next: Link | undefined): Link | undefined => {
    const before = this.#now.links.find((x) => x.id === id)
    this.#now = { ...this.#now, links: put(this.#now.links, id, next) }
    return before
  }
  readonly putSource = (id: SourceId, next: Source | undefined): Source | undefined => {
    const before = this.#now.sources.find((x) => x.id === id)
    this.#now = { ...this.#now, sources: put(this.#now.sources, id, next) }
    return before
  }
}
interface Named {
  readonly id: string
}
const byId = (a: Named, b: Named): number => (a.id < b.id ? -1 : a.id > b.id ? 1 : 0)
const put = <T extends Named>(list: readonly T[], id: string, next: T | undefined): readonly T[] =>
  next === undefined
    ? list.filter((x) => x.id !== id)
    : list.some((x) => x.id === id)
      ? list.map((x) => (x.id === id ? next : x))
      : [...list, next].sort(byId)

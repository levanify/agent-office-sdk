import { taking, CommentId, defineEdit, isRefusal, Moment, PersonId, record, refuse, UserText } from '@office/core'
import { Schema } from 'effect'
import { CommentSaid, commentSaid, commentThere, newComment, signed, Words } from '../../changing/margin-asks.ts'
import { commentPlace } from '../../changing/margin-changes.ts'
import type { HasMargin, WritesMargin } from '../../model/margin.ts'
import { marginUndo } from './put-margin-back.ts'

export const replyToComment = defineEdit<HasMargin, WritesMargin>()({
  name: 'replyToComment',
  version: 1,
  role: 'commenter',
  says: 'Reply to a comment',
  input: taking({ comment: CommentSaid, text: Words }),
  stored: record({ comment: CommentId, id: CommentId, by: PersonId, byName: UserText, when: Moment, text: UserText }),
  refuses: ['deleted', 'resolved'],
  resolve: (file, { comment, text }, context) => {
    const on = commentSaid(file, comment),
      who = signed(context)
    return isRefusal(on)
      ? on
      : isRefusal(who)
        ? who
        : { comment: on.id, id: newComment(context.ids), ...who, text: Schema.decodeUnknownSync(UserText)(text) }
  },
  check: (file, { comment }) =>
    commentThere(file, comment) ??
    (file.margin.comments.some((c) => c.id === comment && !c.open)
      ? refuse('resolved', 'This discussion is resolved. Open it again with resolveComment first')
      : undefined),
  touches: (_file, { comment, id }) => [
    { writes: commentPlace(`${comment}/${id}`), what: 'content' },
    { uses: commentPlace(comment), what: 'existence' },
  ],
  apply: (file, { comment, ...reply }) => {
    const on = file.margin.comments.find((c) => c.id === comment)
    return marginUndo(
      file,
      on === undefined ? {} : { comments: [{ id: comment, to: { ...on, replies: [...on.replies, reply] } }] },
    )
  },
  example: { comment: 'm_1', text: 'Yes, since March' },
})

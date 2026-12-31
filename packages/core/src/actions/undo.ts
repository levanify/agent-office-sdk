import { Schema } from 'effect'
import { forms, giving, taking, word, writes } from '../define/action.ts'
import { answer, basis, callId, id, outcome, taken, told, toldFields } from '../define/fields.ts'

export const undo = writes({
  role: 'commenter',
  does: 'Take back a change, or everything one request did',
  input: taking({
    of: Schema.Array(id)
      .check(Schema.isMinLength(1), Schema.isMaxLength(100))
      .annotate({ description: 'Our IDs of changes, or of one request, from a reply or the history' }),
    changeId: callId,
    ...basis,
  }),
  reply: giving({
    status: word(['done', 'waiting_for_approval', 'needs_review']),
    ...taken,
    revision: Schema.optional(
      Schema.Int.annotate({
        description: 'Final saved revision when just one file was changed without folder changes',
      }),
    ),
    approvalUrl: Schema.optional(Schema.String),
    reviewUrl: Schema.optional(Schema.String),
    ...told,
    ...answer,
  }).annotate(
    forms('status', { ...outcome, done: [...outcome.done, 'revision?'], needs_review: ['reviewUrl'] }, toldFields),
  ),
})

import * as Schema from 'effect/Schema'
import { byDefault } from '../define/by-default.ts'
import { forms, giving, taking, word, writes } from '../define/action.ts'
import { answer, basis, callId, id, taken, version, told, toldFields } from '../define/fields.ts'

export const merge = writes({
  role: 'editor',
  does: 'Merge a draft, or list its conflicts',
  input: taking({
    id,
    draft: id,
    review: Schema.optional(id).annotate({
      description: 'Revision set from fetch draft. Refuse if a reviewed version changed',
    }),
    baseRevision: version,
    close: byDefault(Schema.Boolean, false),
    changeId: callId,
    ...basis,
  }),
  reply: giving({
    ...taken,
    status: word(['merged', 'needs_review', 'closed', 'waiting_for_approval']),
    approvalUrl: Schema.optional(Schema.String),
    revision: Schema.optional(Schema.Int),
    reviewUrl: Schema.optional(Schema.String),
    ...told,
    ...answer,
  }).annotate(
    forms(
      'status',
      {
        merged: ['change', 'revision'],
        needs_review: ['reviewUrl'],
        closed: ['change?', 'revision?'],
        waiting_for_approval: ['approvalUrl'],
      },
      toldFields,
    ),
  ),
})

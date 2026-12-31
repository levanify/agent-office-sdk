import { Schema } from 'effect'
import { forms, giving, word } from './action.ts'
import { answer, id, taken, type } from './fields.ts'

export const createReply = giving({
  status: word(['done', 'waiting_for_approval']).annotate({
    description: 'A person has to say yes first if the copy would show someone content that they cannot open today',
  }),
  approvalUrl: Schema.optional(Schema.String),
  ...taken,
  id: Schema.optional(id),
  type,
  revision: Schema.optional(Schema.Int),
  in: id,
  url: Schema.optional(Schema.String),
  existed: Schema.Boolean,
  draft: Schema.optional(
    id.annotate({
      description: 'What was changed in the other program, as a draft. Nothing is in the file until you merge it',
    }),
  ),
  reviewUrl: Schema.optional(Schema.String),
  notes: Schema.optional(
    Schema.Array(Schema.String)
      .check(Schema.isMaxLength(100))
      .annotate({ description: 'What we could not read exactly, or left out' }),
  ),
  ...answer,
}).annotate(
  forms('status', { done: ['change', 'id', 'revision', 'url'], waiting_for_approval: ['approvalUrl'] }, [
    'draft?',
    'reviewUrl?',
    'notes?',
  ]),
)

import { Schema } from 'effect'
import { forms, giving, taking, writes } from '../define/action.ts'
import {
  answer,
  based,
  callId,
  editBatch,
  id,
  next,
  status,
  taken,
  told,
  toldFields,
  version,
} from '../define/fields.ts'

export const edit = writes({
  role: 'commenter',
  does: 'Apply edits together, or none of them',
  input: taking({
    id,
    draft: Schema.optional(
      Schema.String.check(Schema.isMaxLength(200)).annotate({
        description: '"new" starts a private copy, and its ID goes on with it',
      }),
    ),
    baseRevision: version,
    exactRevision: Schema.optional(
      Schema.Boolean.annotate({
        description:
          'Require baseRevision to match the current main file at save, even for unrelated changes. Not available for folders, file renames or drafts.',
      }),
    ),
    reliedOn: Schema.optional(
      Schema.Array(Schema.String.check(Schema.isMaxLength(500)))
        .check(Schema.isMinLength(1), Schema.isMaxLength(1_000))
        .annotate({
          description:
            'Leave it out, and the edit relies on everything you were shown. Or name the "seen" of single replies, if it depends only on what those showed',
        }),
    ),
    edits: editBatch,
    changeId: callId,
    ...based,
  }),
  reply: giving({
    status,
    approvalUrl: Schema.optional(Schema.String),
    ...taken,
    revision: Schema.optional(Schema.Int),
    draft: Schema.optional(id),
    alsoChanged: Schema.optional(
      Schema.Array(giving({ id, place: Schema.String })).annotate({
        description:
          'What somebody else changed since you read it for this request. The edit was made all the same, as "reliedOn" left it out',
      }),
    ),
    made: Schema.optional(Schema.Array(giving({ as: Schema.String, id: Schema.String, place: Schema.String }))),
    ...told,
    next,
    ...answer,
  }).annotate(
    forms('status', { done: ['change', 'revision'], waiting_for_approval: ['approvalUrl'] }, [
      'draft?',
      'alsoChanged?',
      'made?',
      'next?',
      ...toldFields,
    ]),
  ),
})

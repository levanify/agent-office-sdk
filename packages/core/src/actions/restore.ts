import * as Schema from 'effect/Schema'
import { forms, giving, taking, writes } from '../define/action.ts'
import { answer, basis, callId, id, outcome, status, taken, version, told, toldFields } from '../define/fields.ts'

export const restore = writes({
  role: 'editor',
  does: 'Go back to an old version, or bring something back from the bin',
  input: taking({ id, revision: Schema.optional(version), baseRevision: version, changeId: callId, ...basis }),
  reply: giving({
    status,
    ...taken,
    revision: Schema.optional(Schema.Int),
    approvalUrl: Schema.optional(Schema.String),
    ...told,
    ...answer,
  }).annotate(forms('status', outcome, ['revision?', ...toldFields])),
})

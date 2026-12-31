import * as Schema from 'effect/Schema'
import { giving, taking, writes } from '../define/action.ts'
import { answer, basis, callId, id } from '../define/fields.ts'

export const upload = writes({
  role: 'editor',
  does: 'Get an address to send a file to',
  input: taking({
    name: Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(255)),
    size: Schema.Int.check(Schema.isGreaterThanOrEqualTo(1)),
    in: Schema.optional(Schema.String.check(Schema.isMaxLength(2_000))),
    changeId: callId,
    ...basis,
  }),
  reply: giving({
    uploadId: id,
    url: Schema.optional(Schema.String),
    expires: Schema.optional(Schema.String),
    arrived: Schema.Boolean,
    ...answer,
  }),
})

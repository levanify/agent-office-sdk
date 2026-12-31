import { Schema } from 'effect'
import { giving, reads, taking } from '../define/action.ts'
import { answer, basis, id } from '../define/fields.ts'

export const open = reads({
  role: 'viewer',
  does: 'Show a file beside the conversation',
  input: taking({
    id,
    place: Schema.optional(Schema.String.check(Schema.isMaxLength(2_000))),
    draft: Schema.optional(id.annotate({ description: 'Show this draft of the file, with what it changes' })),
    ...basis,
  }),
  reply: giving({
    url: Schema.String,
    draft: Schema.optional(id.annotate({ description: 'What it shows is this draft, and not the file' })),
    place: Schema.optional(
      Schema.String.annotate({
        description: 'Where it opens, when you named no place: what this request changed last',
      }),
    ),
    ...answer,
  }),
})

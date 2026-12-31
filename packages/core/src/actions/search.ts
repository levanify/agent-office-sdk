import { Schema } from 'effect'
import { giving, reads, taking } from '../define/action.ts'
import { answer, basis, id, kinds, lately, next, page, type } from '../define/fields.ts'

export const search = reads({
  role: 'viewer',
  does: 'Find places across everything you may see. Without a query, it lists workspaces and files',
  order: 'best match first',
  input: taking({
    query: Schema.optional(Schema.String.check(Schema.isMaxLength(1_000))),
    where: Schema.optional(id),
    type: Schema.optional(Schema.Literals(kinds)),
    ...page,
    ...basis,
  }),
  reply: giving({
    results: Schema.Array(
      giving({
        id,
        type,
        title: Schema.String,
        place: Schema.optional(Schema.String),
        text: Schema.optional(Schema.String),
        notCurrent: Schema.optional(
          Schema.Int.annotate({
            description:
              'How many linked numbers of this file are known not to be what their source says now. The text shows them as they are in the file',
          }),
        ),
        notCompared: Schema.optional(
          Schema.Int.annotate({
            description:
              'How many of its linked numbers have a source that was changed and not compared yet. They may be right. fetch compares them',
          }),
        ),
        ...lately,
      }),
    ),
    next,
    ...answer,
  }),
})

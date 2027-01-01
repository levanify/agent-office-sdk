import * as Schema from 'effect/Schema'
import { giving, word } from './action.ts'
import { cell } from './fields.ts'

export const differences = Schema.optional(
  Schema.Array(
    giving({
      category: Schema.optional(Schema.String),
      detail: Schema.optional(Schema.String),
      location: Schema.optional(Schema.String),
      place: Schema.String,
      change: Schema.optional(word(['inserted', 'removed', 'moved', 'changed'])),
      left: Schema.optional(Schema.String).annotate({
        description: 'With comparedWith, the place in the first document',
      }),
      right: Schema.optional(Schema.String).annotate({
        description: 'With comparedWith, the place in the second document',
      }),
      uncertain: Schema.optional(Schema.Boolean).annotate({
        description: 'This could also belong to another place with the same words',
      }),
      before: Schema.optional(cell),
      after: Schema.optional(cell),
      textBefore: Schema.optional(Schema.String),
      textAfter: Schema.optional(Schema.String),
    }),
  ),
)

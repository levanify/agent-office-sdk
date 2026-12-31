import { Schema } from 'effect'
import { giving, word } from './action.ts'
import { id, traceState } from './fields.ts'

export const traceSources = Schema.optional(
  Schema.Array(
    giving({
      place: Schema.String,
      id: Schema.optional(id),
      pivotRow: Schema.optional(
        id.annotate({
          description:
            'Stable source row of a direct pivot contribution. Use as place in a content read to inspect the row.',
        }),
      ),
      link: Schema.optional(Schema.String.annotate({ description: 'The ID of the link, for a linked number' })),
      from: Schema.String,
      state: Schema.optional(
        word(traceState).annotate({
          description:
            'cited: a source is named. no_source: typed, and nothing says where it is from. calculated: from what stands below it, one step deeper. The others are about a linked number, as in notCurrent',
        }),
      ),
      by: Schema.optional(
        Schema.String.annotate({ description: 'Who typed it last. With "when", for a number without a source' }),
      ),
      when: Schema.optional(Schema.String),
      depth: Schema.optional(Schema.Int),
      value: Schema.optional(Schema.String),
      lastKnown: Schema.optional(
        Schema.String.annotate({ description: 'For gone: what the source said last. Not a number to use' }),
      ),
      now: Schema.optional(Schema.String.annotate({ description: 'What the source says now, when that has changed' })),
    }),
  ),
)

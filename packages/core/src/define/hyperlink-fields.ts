import { Schema } from 'effect'
import { giving } from './action.ts'

export const hyperlinks = Schema.optional(
  Schema.Array(
    giving({
      to: Schema.String.annotate({
        description: 'A permitted address or the current slide destination, such as Slide 3',
      }),
      tip: Schema.optional(Schema.String),
      part: Schema.optional(
        giving({ from: Schema.Natural, to: Schema.Natural }).annotate({
          description: 'Text offsets from zero, excluding the end. Omitted for a whole shape',
        }),
      ),
    }),
  ).annotate({ description: 'Links on the requested slide shape or table cell' }),
)

const navigationAction = Schema.Union([
  giving({ slide: Schema.String }),
  giving({ return: Schema.Literal(true) }),
  giving({ sequence: Schema.Array(Schema.String) }),
])
export const navigation = Schema.optional(
  giving({ click: Schema.optional(navigationAction), hover: Schema.optional(navigationAction) }).annotate({
    description: 'Internal slide actions on this shape',
  }),
)

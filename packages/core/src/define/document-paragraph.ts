import * as Schema from 'effect/Schema'
import { giving, word } from './action.ts'

const colour = Schema.String.check(Schema.isPattern(/^#[0-9a-fA-F]{6}$/))
const line = Schema.optional(
  giving({ width: Schema.Finite.check(Schema.isGreaterThan(0)), colour, kind: Schema.String }),
)
export const documentParagraph = giving({
  style: Schema.optional(Schema.String),
  align: word(['left', 'centre', 'right', 'justified', 'distributed']),
  indent: Schema.Finite,
  indentRight: Schema.optional(Schema.Finite),
  firstLine: Schema.Finite.annotate({ description: 'Beyond the indent. Negative when the first line hangs' }),
  spaceBefore: Schema.Finite,
  spaceAfter: Schema.Finite,
  lineSpacing: Schema.Union([
    Schema.Finite.check(Schema.isGreaterThan(0)),
    giving({ points: Schema.Finite.check(Schema.isGreaterThan(0)), least: Schema.optional(Schema.Boolean) }),
  ]),
  tabs: Schema.optional(
    Schema.Array(
      giving({
        at: Schema.Finite,
        align: word(['left', 'center', 'right', 'decimal', 'bar']),
        leader: Schema.optional(Schema.String),
      }),
    ),
  ),
  fill: Schema.optional(colour),
  lines: Schema.optional(giving({ above: line, below: line, left: line, right: line, between: line })),
  rightToLeft: Schema.optional(Schema.Boolean),
  widowControl: Schema.optional(Schema.Boolean),
  keepWithNext: Schema.optional(Schema.Boolean),
  keepLinesTogether: Schema.optional(Schema.Boolean),
  startOnNewPage: Schema.optional(Schema.Boolean),
}).annotate({
  description:
    'What the style and the direct settings give, in points and in the words of setParagraphStyle. A setting left out is the usual one',
})

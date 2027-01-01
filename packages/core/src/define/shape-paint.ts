import * as Schema from 'effect/Schema'
import { giving, word } from './action.ts'
const share = Schema.Finite.check(Schema.isGreaterThanOrEqualTo(0), Schema.isLessThanOrEqualTo(1))
const ink = { colour: Schema.String.check(Schema.isPattern(/^#[a-fA-F0-9]{6}$/)), opacity: share }
export const shapePaint = Schema.optional(
  giving({
    fill: Schema.Union([
      giving({ kind: Schema.Literal('none') }),
      giving({ kind: Schema.Literal('pattern') }),
      giving({ kind: Schema.Literal('picture') }),
      giving({ kind: Schema.Literal('solid'), ...ink }),
      giving({
        kind: Schema.Literal('gradient'),
        shape: word(['line', 'circle', 'rect', 'shape']),
        angle: Schema.Finite,
        stops: Schema.Array(giving({ ...ink, at: share })).check(Schema.isMinLength(2)),
        editable: Schema.Boolean,
      }),
    ]),
    line: Schema.optional(
      giving({
        ...ink,
        width: Schema.Finite.check(Schema.isGreaterThanOrEqualTo(0)),
        dash: Schema.String,
        custom: Schema.optional(Schema.Array(Schema.Finite)),
      }),
    ),
  }),
)

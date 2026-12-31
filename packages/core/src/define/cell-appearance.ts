import * as Schema from 'effect/Schema'
import { giving, word } from './action.ts'

const source = word(['cell', 'style', 'none'])
const colour = Schema.String
const edge = Schema.Array(
  giving({
    source,
    kind: word(['line', 'none']),
    colour: Schema.optional(colour),
    width: Schema.optional(Schema.Finite),
    opacity: Schema.optional(Schema.Finite),
    dash: Schema.optional(Schema.String),
  }),
)
export const cellAppearance = giving({
  style: Schema.optional(Schema.String),
  fill: giving({
    source,
    kind: word(['none', 'solid', 'gradient', 'picture', 'pattern']),
    colour: Schema.optional(colour),
    opacity: Schema.optional(Schema.Finite),
  }),
  margins: giving({ left: Schema.Finite, right: Schema.Finite, top: Schema.Finite, bottom: Schema.Finite }),
  anchor: word(['top', 'middle', 'bottom']),
  borders: giving({ left: edge, right: edge, top: edge, bottom: edge }).annotate({
    description: 'One visible edge for each adjacent row or column, in reading order',
  }),
  runs: Schema.Array(
    giving({
      text: Schema.String,
      font: Schema.String,
      size: Schema.Finite,
      colour,
      bold: Schema.Boolean,
      italic: Schema.Boolean,
      paragraph: Schema.Int.check(Schema.isGreaterThan(0)),
    }),
  ),
  warnings: Schema.optional(Schema.Array(Schema.String)),
})

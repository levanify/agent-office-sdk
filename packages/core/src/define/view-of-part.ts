import * as Schema from 'effect/Schema'
import { giving, word } from './action.ts'
import { plain } from './fields.ts'

const text = Schema.optional(Schema.String),
  yes = Schema.optional(Schema.Boolean),
  frame = giving({ x: Schema.Finite, y: Schema.Finite, width: Schema.Finite, height: Schema.Finite })
const line = giving({ name: Schema.String, at: Schema.Finite, size: Schema.Finite })
export const viewOfPart = giving({
  kind: word(['grid', 'page']),
  place: Schema.String,
  name: Schema.String,
  width: Schema.Finite,
  height: Schema.Finite,
  drawing: Schema.String.annotate({ description: 'An SVG picture of the part, packed with gzip, as base64' }),
  notExact: Schema.optional(Schema.Array(Schema.String)),
  about: text,
  turns: giving({ number: Schema.Int, of: Schema.Int, before: text, after: text }),
  further: Schema.optional(giving({ above: text, below: text, left: text, right: text })),
  grid: Schema.optional(
    giving({
      sheet: Schema.String,
      rows: Schema.Array(line).check(Schema.isMaxLength(2_000)),
      columns: Schema.Array(line).check(Schema.isMaxLength(2_000)),
      date1904: Schema.Boolean,
      cells: Schema.Array(
        giving({
          at: Schema.String,
          shown: Schema.String,
          value: Schema.optional(plain),
          formula: text,
          format: text,
          quoted: yes,
          across: Schema.optional(Schema.Int),
          down: Schema.optional(Schema.Int),
          why: text,
        }),
      ).check(Schema.isMaxLength(10_000)),
    }),
  ),
  spots: Schema.optional(
    Schema.Array(
      giving({
        id: Schema.String,
        place: Schema.String,
        kind: Schema.String,
        frame,
        text: Schema.String,
        wording: giving({
          size: Schema.Finite,
          bold: Schema.Boolean,
          align: word(['left', 'centre', 'right', 'justify']),
          anchor: Schema.optional(word(['middle', 'bottom'])),
        }),
        linked: yes,
        why: text,
      }),
    ).check(Schema.isMaxLength(10_000)),
  ),
})

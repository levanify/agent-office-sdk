import { Schema } from 'effect'
import { giving, word } from './action.ts'

const colour = Schema.String.check(Schema.isPattern(/^#[0-9a-fA-F]{6}$/))
const edge = Schema.NullOr(
  giving({
    width: Schema.Finite.check(Schema.isGreaterThan(0)),
    colour,
    kind: Schema.optional(Schema.String),
    space: Schema.optional(Schema.Finite),
  }),
)
const format = giving({
  width: Schema.Finite.check(Schema.isGreaterThan(0)),
  columnWidths: Schema.Array(Schema.Finite.check(Schema.isGreaterThan(0))).check(Schema.isMinLength(1)),
  fill: Schema.NullOr(colour),
  vertical: word(['top', 'middle', 'bottom']),
  alignment: word(['left', 'right', 'centre', 'justified', 'distributed']),
  borders: giving({ top: edge, bottom: edge, left: edge, right: edge }),
})
const fragment = giving({
  page: Schema.Int.check(Schema.isGreaterThan(0)),
  row: Schema.Int.check(Schema.isGreaterThan(0)),
  repeated: Schema.Boolean,
  x: Schema.Finite,
  y: Schema.Finite,
  width: Schema.Finite.check(Schema.isGreaterThanOrEqualTo(0)),
  height: Schema.Finite.check(Schema.isGreaterThanOrEqualTo(0)),
})
const flow = giving({
  row: Schema.String.check(Schema.isMinLength(1)),
  headingRows: Schema.Natural,
  rowsMayBreak: Schema.Boolean,
  fragments: Schema.optional(
    Schema.Array(fragment).annotate({
      description:
        'Physical page and row numbers begin at one. Repeated headings share the original cell ID. Positions and sizes are in points.',
    }),
  ),
})
export const documentCell = giving({
  expression: Schema.optional(
    Schema.String.check(
      Schema.isMinLength(2),
      Schema.isMaxLength(256),
      Schema.isPattern(/^=[A-Za-z0-9 +*():./-]+$/),
    ).annotate({ description: 'Live arithmetic field in this cell. The text is the displayed result.' }),
  ),
  table: Schema.String.check(Schema.isMinLength(1)),
  anchor: Schema.String.check(Schema.isPattern(/^[A-Z]+[1-9][0-9]*$/)),
  rowSpan: Schema.Int.check(Schema.isGreaterThan(0)),
  columnSpan: Schema.Int.check(Schema.isGreaterThan(0)),
  format: Schema.optional(
    format.annotate({
      description: 'Resolved column widths in points, first paragraph alignment, fill and edge styles',
    }),
  ),
  flow: Schema.optional(
    flow.annotate({
      description: 'Stable row ID, repeated header count, row break permission and available page fragments',
    }),
  ),
}).annotate({
  description:
    'Document table ID, upper left cell address and dimensions. Use the object ID as cells in mergeTableCells with merge false to split this cell.',
})

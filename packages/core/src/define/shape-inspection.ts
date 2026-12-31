import { tableCell, tableGrid } from './table-grid.ts'
import { model3d } from './model-view.ts'
import * as Schema from 'effect/Schema'
import { shapePath } from './shape-path.ts'
import { shapePaint } from './shape-paint.ts'
import { giving, word } from './action.ts'
import { connectorFields } from './connector-fields.ts'
import { picturePlacement } from './picture-placement.ts'

const anchors = Schema.Array(Schema.String.check(Schema.isMinLength(1)))
export const shapeInspection = {
  ...connectorFields,
  description: Schema.optional(Schema.String).annotate({ description: 'Alternative text' }),
  shapePaint,
  shapePath,
  model3d,
  tableCell,
  tableGrid,
  diagram: Schema.optional(
    giving({
      layout: word(['down', 'right']),
      nodes: Schema.Array(
        giving({
          id: Schema.Int.check(Schema.isGreaterThan(0), Schema.isLessThanOrEqualTo(1000000)),
          parent: Schema.NullOr(Schema.Int.check(Schema.isGreaterThan(0), Schema.isLessThanOrEqualTo(1000000))),
          text: Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(500)),
        }),
      ).check(Schema.isMinLength(1), Schema.isMaxLength(128)),
    }),
  ),
  shapePlacement: Schema.optional(
    giving({
      frame: picturePlacement.schema.members[0].schema.fields.frame.annotate({
        description: 'Slide points before the net rotation in degrees and flips',
      }),
      groups: anchors.annotate({ description: 'Containing group addresses, outermost first' }),
      depth: Schema.Natural.annotate({ description: 'Layer among siblings, zero at the back' }),
      members: Schema.optional(anchors).annotate({ description: 'Direct members of this group, back to front' }),
    }),
  ),
}

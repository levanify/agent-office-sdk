import { Schema } from 'effect'
import { taking, byDefault } from '@office/core'
const point = Schema.Finite.check(Schema.isGreaterThanOrEqualTo(-100_000), Schema.isLessThanOrEqualTo(100_000)),
  size = Schema.Finite.check(Schema.isGreaterThanOrEqualTo(0), Schema.isLessThanOrEqualTo(100_000))
export const PlaceInput = taking({
  x: point,
  y: point,
  width: size,
  height: size,
  rotation: byDefault(Schema.Finite.check(Schema.isGreaterThanOrEqualTo(-3600), Schema.isLessThanOrEqualTo(3600)), 0),
  flipH: byDefault(Schema.Boolean, false),
  flipV: byDefault(Schema.Boolean, false),
}).annotate({ description: 'In points, from the top left corner of the slide. A widescreen slide is 960 by 540' })
export const ShapeName = Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(200))

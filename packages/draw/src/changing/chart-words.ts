import { Schema } from 'effect'
import { taking } from '@office/core'
import { labelContents, labelPlaces } from '../charts/chart-spec.ts'
import { ChartColour, dashNames } from '../charts/looks.ts'

export const ChartAt = Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(2_000)).annotate({
  description: 'Chart, e.g. Slide 3/Chart 2, Revenue!Chart 1 or document chart 1.',
})
export const SeriesRef = Schema.Union([
  Schema.String.check(Schema.isMaxLength(2_000)),
  Schema.Int.check(Schema.isGreaterThanOrEqualTo(1), Schema.isLessThanOrEqualTo(255)),
]).annotate({ description: 'Series name, or number from 1' })
export const PointRef = Schema.Union([
  Schema.String.check(Schema.isMaxLength(2_000)),
  Schema.Int.check(Schema.isGreaterThanOrEqualTo(1), Schema.isLessThanOrEqualTo(1_048_576)),
]).annotate({ description: 'Point label, e.g. "2024", or number from 1' })
export const Words = taking({
  size: Schema.optional(Schema.Finite.check(Schema.isGreaterThanOrEqualTo(1), Schema.isLessThanOrEqualTo(400))),
  bold: Schema.optional(Schema.Boolean),
  italic: Schema.optional(Schema.Boolean),
  colour: Schema.optional(ChartColour),
  font: Schema.optional(Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(200))),
})
export const LabelLook = taking({
  shows: Schema.optional(
    Schema.Array(Schema.Literals(labelContents)).check(Schema.isMinLength(1), Schema.isMaxLength(6)),
  ),
  place: Schema.optional(Schema.Literals(labelPlaces)),
  format: Schema.optional(
    Schema.NullOr(Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(255))).annotate({
      description: 'null follows the cells',
    }),
  ),
  separator: Schema.optional(Schema.String.check(Schema.isMaxLength(10))),
  words: Schema.optional(Words),
})
export const LineLook = taking({
  colour: Schema.optional(ChartColour),
  width: Schema.optional(
    Schema.Finite.check(Schema.isGreaterThanOrEqualTo(0), Schema.isLessThanOrEqualTo(1_584)).annotate({
      description: 'Line points',
    }),
  ),
  dash: Schema.optional(Schema.Literals(dashNames)),
})
export const GridLook = Schema.Union([Schema.Literals(['none', 'quiet']), ChartColour])
const size = Schema.optional(Schema.Finite.check(Schema.isGreaterThanOrEqualTo(20), Schema.isLessThanOrEqualTo(5_000)))
export const ChartPlace = taking({
  x: Schema.optional(Schema.Finite.check(Schema.isGreaterThanOrEqualTo(-100_000), Schema.isLessThanOrEqualTo(100_000))),
  y: Schema.optional(Schema.Finite.check(Schema.isGreaterThanOrEqualTo(-100_000), Schema.isLessThanOrEqualTo(100_000))),
  width: size,
  height: size,
}).annotate({ description: 'Points from the slide top left. Omitted is automatic. Sheets anchor at a cell.' })
export const ChartSize = taking({
  width: size.annotate({ description: 'In points. Left out, as wide as the text, up to 6.5 inches' }),
  height: size,
})

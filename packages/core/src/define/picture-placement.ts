import { Schema } from 'effect'
import { giving, word } from './action.ts'

const opacity = Schema.Finite.check(Schema.isGreaterThanOrEqualTo(0), Schema.isLessThanOrEqualTo(1))
const colour = Schema.String.check(Schema.isPattern(/^#[0-9A-Fa-f]{6}$/))
export const picturePlacement = Schema.optional(
  giving({
    effects: Schema.optional(
      giving({
        bounds: giving({
          x: Schema.Finite,
          y: Schema.Finite,
          width: Schema.Finite.check(Schema.isGreaterThanOrEqualTo(0)),
          height: Schema.Finite.check(Schema.isGreaterThanOrEqualTo(0)),
        }).annotate({
          description: 'Conservative slide bounds including border, glow, shadow and reflection, in points',
        }),
        glow: Schema.optional(
          giving({
            radius: Schema.Finite.check(Schema.isGreaterThanOrEqualTo(1), Schema.isLessThanOrEqualTo(100)),
            colour,
            opacity,
          }),
        ),
        reflection: Schema.optional(
          giving({
            distance: Schema.Finite.check(Schema.isGreaterThanOrEqualTo(0), Schema.isLessThanOrEqualTo(100)),
            length: Schema.Finite.check(Schema.isGreaterThanOrEqualTo(0.01), Schema.isLessThanOrEqualTo(1)),
            opacity,
          }),
        ),
        filter: Schema.optional(word(['grayscale', 'blackWhite', 'sepia'])),
        shadow: Schema.optional(
          giving({
            blur: Schema.Finite.check(Schema.isGreaterThanOrEqualTo(0)),
            distance: Schema.Finite.check(Schema.isGreaterThanOrEqualTo(0)),
            angle: Schema.Finite,
            colour,
            opacity,
          }),
        ),
        border: Schema.optional(
          giving({ width: Schema.Finite.check(Schema.isGreaterThanOrEqualTo(0)), colour, opacity }),
        ),
      }),
    ),
    rendition: Schema.optional(
      word(['svg', 'bitmap', 'bitmapFallback', 'unavailable']).annotate({
        description: 'Active picture source. bitmapFallback means the SVG could not be displayed',
      }),
    ),
    crop: giving({ left: Schema.Finite, top: Schema.Finite, right: Schema.Finite, bottom: Schema.Finite }).annotate({
      description: 'Shares of the source bitmap removed at each edge. Negative values extend the frame',
    }),
    frame: giving({
      x: Schema.Finite,
      y: Schema.Finite,
      width: Schema.Finite.check(Schema.isGreaterThanOrEqualTo(0)),
      height: Schema.Finite.check(Schema.isGreaterThanOrEqualTo(0)),
      rotation: Schema.Finite,
      flipH: Schema.Boolean,
      flipV: Schema.Boolean,
    }).annotate({ description: 'Visible picture frame in slide points before rotation in degrees and flips' }),
  }),
)

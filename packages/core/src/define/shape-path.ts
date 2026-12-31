import * as Schema from 'effect/Schema'
import { giving } from './action.ts'
const coordinate = Schema.Finite.check(Schema.isGreaterThanOrEqualTo(-100000), Schema.isLessThanOrEqualTo(100000))
export const shapePath = Schema.optional(
  giving({
    contours: Schema.Array(
      giving({
        hole: Schema.Boolean,
        vertices: Schema.Array(giving({ x: coordinate, y: coordinate })).check(
          Schema.isMinLength(3),
          Schema.isMaxLength(256),
        ),
      }),
    ).check(Schema.isMinLength(1), Schema.isMaxLength(85)),
  }),
)

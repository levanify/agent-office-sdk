import * as Schema from 'effect/Schema'
import { giving } from './action.ts'
const coordinate = Schema.Finite.check(Schema.isGreaterThanOrEqualTo(-1), Schema.isLessThanOrEqualTo(1))
const index = Schema.Int.check(Schema.isGreaterThanOrEqualTo(0), Schema.isLessThanOrEqualTo(255))
const angle = Schema.Finite.check(Schema.isGreaterThanOrEqualTo(-360), Schema.isLessThanOrEqualTo(360))
export const model3d = Schema.optional(
  giving({
    format: Schema.Literal('glb'),
    fallback: Schema.Literal('png'),
    asset: giving({
      vertices: Schema.Array(giving({ x: coordinate, y: coordinate, z: coordinate })).check(
        Schema.isMinLength(3),
        Schema.isMaxLength(256),
      ),
      triangles: Schema.Array(giving({ a: index, b: index, c: index })).check(
        Schema.isMinLength(1),
        Schema.isMaxLength(256),
      ),
      colour: Schema.String.check(Schema.isPattern(/^#[0-9A-Fa-f]{6}$/)),
    }),
    rotation: giving({ x: angle, y: angle, z: angle }),
    camera: giving({
      distance: Schema.Finite.check(Schema.isGreaterThanOrEqualTo(3), Schema.isLessThanOrEqualTo(12)),
      fieldOfView: Schema.Finite.check(Schema.isGreaterThanOrEqualTo(15), Schema.isLessThanOrEqualTo(90)),
    }),
  }),
)

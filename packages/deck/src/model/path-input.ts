import { Schema } from 'effect'
import { oneBy, taking } from '@office/core'
import { At } from './targets.ts'
import { ShapeName } from './place-input.ts'

const dimension = Schema.Finite.check(Schema.isGreaterThanOrEqualTo(-100000), Schema.isLessThanOrEqualTo(100000))
const point = taking({ x: dimension, y: dimension })
const index = Schema.Int.check(Schema.isGreaterThanOrEqualTo(0), Schema.isLessThanOrEqualTo(255))
const vertex = { shape: At, contour: index, vertex: index } as const
export const ShapePathEdit = oneBy('operation', [
  taking({
    operation: Schema.Literal('create'),
    slide: At,
    name: Schema.optional(ShapeName),
    vertices: Schema.Array(point).check(Schema.isMinLength(3), Schema.isMaxLength(256)),
  }),
  taking({
    operation: Schema.Literals(['union', 'subtract', 'intersect', 'combine', 'fragment']),
    operands: Schema.Array(At).check(Schema.isMinLength(2), Schema.isMaxLength(8)),
  }),
  taking({ operation: Schema.Literals(['move', 'insert']), ...vertex, point }),
  taking({ operation: Schema.Literal('remove'), ...vertex }),
])

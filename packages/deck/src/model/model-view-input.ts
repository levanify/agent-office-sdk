import { Schema } from 'effect'
import { oneBy, taking } from '@office/core'
import { At } from './targets.ts'
import { ShapeName, PlaceInput } from './place-input.ts'

const position = taking({
  x: PlaceInput.fields.x,
  y: PlaceInput.fields.y,
  width: Schema.Finite.check(Schema.isGreaterThanOrEqualTo(1), Schema.isLessThanOrEqualTo(4096)),
  height: Schema.Finite.check(Schema.isGreaterThanOrEqualTo(1), Schema.isLessThanOrEqualTo(4096)),
})
const axis = Schema.Finite.check(Schema.isGreaterThanOrEqualTo(-1), Schema.isLessThanOrEqualTo(1))
const vertex = taking({ x: axis, y: axis, z: axis })
const index = Schema.Int.check(Schema.isGreaterThanOrEqualTo(0), Schema.isLessThanOrEqualTo(255))
export const ModelAsset = taking({
  vertices: Schema.Array(vertex).check(Schema.isMinLength(3), Schema.isMaxLength(256)),
  triangles: Schema.Array(taking({ a: index, b: index, c: index })).check(
    Schema.isMinLength(1),
    Schema.isMaxLength(256),
  ),
  colour: Schema.String.check(Schema.isPattern(/^#[0-9A-Fa-f]{6}$/)),
})
const angle = Schema.Finite.check(Schema.isGreaterThanOrEqualTo(-360), Schema.isLessThanOrEqualTo(360))
export const Rotation = taking({ x: angle, y: angle, z: angle })
export const Camera = taking({
  distance: Schema.Finite.check(Schema.isGreaterThanOrEqualTo(3), Schema.isLessThanOrEqualTo(12)),
  fieldOfView: Schema.Finite.check(Schema.isGreaterThanOrEqualTo(15), Schema.isLessThanOrEqualTo(90)),
})
export const ModelViewEdit = oneBy('action', [
  taking({
    action: Schema.Literal('create'),
    slide: At,
    name: Schema.optional(ShapeName),
    position,
    asset: ModelAsset,
    rotation: Rotation,
    camera: Camera,
  }),
  taking({
    action: Schema.Literal('view'),
    model: At,
    rotation: Schema.optional(Rotation),
    camera: Schema.optional(Camera),
  }),
])
export type ModelAsset = typeof ModelAsset.Type
export type Rotation = typeof Rotation.Type
export type Camera = typeof Camera.Type
export type ModelViewEdit = typeof ModelViewEdit.Type

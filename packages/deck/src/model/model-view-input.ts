import { z } from 'zod'
import { At } from './targets.ts'
import { ShapeName, PlaceInput } from './place-input.ts'

const position = z.strictObject({
  x: PlaceInput.shape.x,
  y: PlaceInput.shape.y,
  width: z.number().min(1).max(4096),
  height: z.number().min(1).max(4096),
})
const axis = z.number().min(-1).max(1)
const vertex = z.strictObject({ x: axis, y: axis, z: axis })
const index = z.number().int().min(0).max(255)
export const ModelAsset = z.strictObject({
  vertices: z.array(vertex).min(3).max(256),
  triangles: z
    .array(z.strictObject({ a: index, b: index, c: index }))
    .min(1)
    .max(256),
  colour: z.string().regex(/^#[0-9A-Fa-f]{6}$/),
})
const angle = z.number().min(-360).max(360)
export const Rotation = z.strictObject({ x: angle, y: angle, z: angle })
export const Camera = z.strictObject({ distance: z.number().min(3).max(12), fieldOfView: z.number().min(15).max(90) })
export const ModelViewEdit = z.discriminatedUnion('action', [
  z.strictObject({
    action: z.literal('create'),
    slide: At,
    name: ShapeName.optional(),
    position,
    asset: ModelAsset,
    rotation: Rotation,
    camera: Camera,
  }),
  z.strictObject({ action: z.literal('view'), model: At, rotation: Rotation.optional(), camera: Camera.optional() }),
])
export type ModelAsset = z.infer<typeof ModelAsset>
export type Rotation = z.infer<typeof Rotation>
export type Camera = z.infer<typeof Camera>
export type ModelViewEdit = z.infer<typeof ModelViewEdit>

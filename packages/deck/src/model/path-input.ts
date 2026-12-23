import { z } from 'zod'
import { At } from './targets.ts'
import { ShapeName } from './place-input.ts'

const dimension = z.number().min(-100000).max(100000)
const point = z.strictObject({ x: dimension, y: dimension })
const index = z.number().int().min(0).max(255)
const vertex = { shape: At, contour: index, vertex: index } as const
export const ShapePathEdit = z.discriminatedUnion('operation', [
  z.strictObject({
    operation: z.literal('create'),
    slide: At,
    name: ShapeName.optional(),
    vertices: z.array(point).min(3).max(256),
  }),
  z.strictObject({
    operation: z.enum(['union', 'subtract', 'intersect', 'combine', 'fragment']),
    operands: z.array(At).min(2).max(8),
  }),
  z.strictObject({ operation: z.enum(['move', 'insert']), ...vertex, point }),
  z.strictObject({ operation: z.literal('remove'), ...vertex }),
])

import { z } from 'zod'
import { giving } from './action.ts'
const coordinate = z.number().min(-1).max(1)
const index = z.number().int().min(0).max(255)
const angle = z.number().min(-360).max(360)
export const model3d = giving({
  format: z.literal('glb'),
  fallback: z.literal('png'),
  asset: giving({
    vertices: z
      .array(giving({ x: coordinate, y: coordinate, z: coordinate }))
      .min(3)
      .max(256),
    triangles: z
      .array(giving({ a: index, b: index, c: index }))
      .min(1)
      .max(256),
    colour: z.string().regex(/^#[0-9A-Fa-f]{6}$/),
  }),
  rotation: giving({ x: angle, y: angle, z: angle }),
  camera: giving({ distance: z.number().min(3).max(12), fieldOfView: z.number().min(15).max(90) }),
}).optional()

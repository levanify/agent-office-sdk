import { z } from 'zod'
const point = z.number().min(-100_000).max(100_000), size = z.number().min(0).max(100_000)
export const PlaceInput = z.strictObject({ x: point, y: point, width: size, height: size, rotation: z.number().min(-3600).max(3600).default(0), flipH: z.boolean().default(false), flipV: z.boolean().default(false) }).describe('In points, from the top left corner of the slide. A widescreen slide is 960 by 540')
export const ShapeName = z.string().min(1).max(200)

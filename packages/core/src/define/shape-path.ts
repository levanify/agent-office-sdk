import { z } from 'zod'
import { giving } from './action.ts'
const coordinate = z.number().min(-100000).max(100000)
export const shapePath = giving({
  contours: z
    .array(
      giving({
        hole: z.boolean(),
        vertices: z
          .array(giving({ x: coordinate, y: coordinate }))
          .min(3)
          .max(256),
      }),
    )
    .min(1)
    .max(85),
}).optional()

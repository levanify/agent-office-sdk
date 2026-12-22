import { z } from 'zod'
import { giving } from './action.ts'
export const picture = giving({
  type: z.enum(['image/png', 'image/jpeg', 'image/bmp', 'image/gif']),
  across: z.int().positive(),
  down: z.int().positive(),
})
  .optional()
  .describe('Original media type and pixel dimensions. Use the frame ID to move or resize.')
export const ink = giving({
  colour: z.string().regex(/^#[0-9a-fA-F]{6}$/),
  width: z.number().positive().max(1000),
  count: z.int().min(2).max(4096),
  samples: z
    .array(giving({ x: z.number().nonnegative(), y: z.number().nonnegative(), pressure: z.number().positive().max(1) }))
    .min(2)
    .max(4096)
    .optional(),
})
  .optional()
  .describe('Read this frame by ID for the original frame-local samples, indexed from zero.')

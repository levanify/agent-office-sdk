import { z } from 'zod'
import { giving } from './action.ts'
export const buildFields = {
  builds: z
    .array(
      giving({
        order: z.int().positive(),
        phase: z.enum(['entrance', 'emphasis', 'exit']),
        startMs: z.int().nonnegative(),
        durationMs: z.int().positive(),
        delayMs: z.int().nonnegative(),
      }),
    )
    .optional(),
  motion: giving({
    atMs: z.int().nonnegative(),
    opacity: z.number().min(0).max(1),
    scale: z.number().positive(),
  }).optional(),
} as const

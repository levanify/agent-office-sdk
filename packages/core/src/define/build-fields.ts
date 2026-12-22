import { z } from 'zod'
import { giving } from './action.ts'
const pathPoint = giving({ x: z.number(), y: z.number() })
export const buildFields = {
  motionPath: giving({ trigger: z.string(), durationMs: z.int().positive(), points: z.array(pathPoint) }).optional(),
  morph: z
    .union([
      giving({ from: z.string(), match: z.enum(['name', 'id']) }),
      giving({ from: z.null(), match: z.literal('fade') }),
    ])
    .optional(),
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
    offset: pathPoint.optional(),
    atMs: z.int().nonnegative(),
    opacity: z.number().min(0).max(1),
    scale: z.number().positive(),
  }).optional(),
} as const

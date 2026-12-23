import { z } from 'zod'
import { giving } from './action.ts'
const pathPoint = giving({ x: z.number(), y: z.number() })
const clipSettings = {
  durationMs: z.int().positive(),
  playback: z.enum(['click', 'automatic']),
  startMs: z.int().nonnegative(),
  endMs: z.int().positive(),
  fadeInMs: z.int().nonnegative(),
  fadeOutMs: z.int().nonnegative(),
  bookmarks: z.array(giving({ name: z.string(), atMs: z.int().nonnegative() })),
}
export const buildFields = {
  media: z
    .union([
      giving({ kind: z.literal('audio'), format: z.literal('audio/wav'), ...clipSettings }),
      giving({
        kind: z.literal('video'),
        format: z.literal('video/mp4'),
        poster: z.enum(['image/png', 'image/jpeg']),
        width: z.int().positive(),
        height: z.int().positive(),
        ...clipSettings,
      }),
    ])
    .optional(),
  ink: z.array(z.array(pathPoint)).optional(),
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

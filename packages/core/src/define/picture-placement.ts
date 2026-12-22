import { z } from 'zod'
import { giving } from './action.ts'

export const picturePlacement = giving({
  crop: giving({ left: z.number(), top: z.number(), right: z.number(), bottom: z.number() }).describe(
    'Shares of the source bitmap removed at each edge. Negative values extend the frame',
  ),
  frame: giving({
    x: z.number(),
    y: z.number(),
    width: z.number().nonnegative(),
    height: z.number().nonnegative(),
    rotation: z.number(),
    flipH: z.boolean(),
    flipV: z.boolean(),
  }).describe('Visible picture frame in slide points before rotation in degrees and flips'),
}).optional()

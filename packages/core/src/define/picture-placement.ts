import { z } from 'zod'
import { giving } from './action.ts'

const opacity = z.number().min(0).max(1)
const colour = z.string().regex(/^#[0-9A-Fa-f]{6}$/)
export const picturePlacement = giving({
  effects: giving({
    bounds: giving({
      x: z.number(),
      y: z.number(),
      width: z.number().nonnegative(),
      height: z.number().nonnegative(),
    }).describe('Conservative slide bounds including border, glow, shadow and reflection, in points'),
    glow: giving({ radius: z.number().min(1).max(100), colour, opacity }).optional(),
    reflection: giving({
      distance: z.number().min(0).max(100),
      length: z.number().min(0.01).max(1),
      opacity,
    }).optional(),
    filter: z.enum(['grayscale', 'blackWhite', 'sepia']).optional(),
    shadow: giving({
      blur: z.number().nonnegative(),
      distance: z.number().nonnegative(),
      angle: z.number(),
      colour,
      opacity,
    }).optional(),
    border: giving({ width: z.number().nonnegative(), colour, opacity }).optional(),
  }).optional(),
  rendition: z
    .enum(['svg', 'bitmap', 'bitmapFallback', 'unavailable'])
    .optional()
    .describe('Active picture source. bitmapFallback means the SVG could not be displayed'),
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

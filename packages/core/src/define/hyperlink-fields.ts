import { z } from 'zod'
import { giving } from './action.ts'

export const hyperlinks = z
  .array(
    giving({
      to: z.string().describe('A permitted address or the current slide destination, such as Slide 3'),
      tip: z.string().optional(),
      part: giving({ from: z.int().nonnegative(), to: z.int().nonnegative() })
        .optional()
        .describe('Text offsets from zero, excluding the end. Omitted for a whole shape'),
    }),
  )
  .optional()
  .describe('Links on the requested slide shape or table cell')

const navigationAction = z.union([
  giving({ slide: z.string() }),
  giving({ return: z.literal(true) }),
  giving({ sequence: z.array(z.string()) }),
])
export const navigation = giving({ click: navigationAction.optional(), hover: navigationAction.optional() })
  .optional()
  .describe('Internal slide actions on this shape')

import { z } from 'zod'
import { giving, word } from './action.ts'
const share = z.number().min(0).max(1)
const ink = { colour: z.string().regex(/^#[a-fA-F0-9]{6}$/), opacity: share }
export const shapePaint = giving({
  fill: z.union([
    giving({ kind: z.literal('none') }),
    giving({ kind: z.literal('pattern') }),
    giving({ kind: z.literal('picture') }),
    giving({ kind: z.literal('solid'), ...ink }),
    giving({
      kind: z.literal('gradient'),
      shape: word(['line', 'circle', 'rect', 'shape']),
      angle: z.number(),
      stops: z.array(giving({ ...ink, at: share })).min(2),
      editable: z.boolean(),
    }),
  ]),
  line: giving({
    ...ink,
    width: z.number().nonnegative(),
    dash: z.string(),
    custom: z.array(z.number()).optional(),
  }).optional(),
}).optional()

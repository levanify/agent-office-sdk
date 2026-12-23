import { z } from 'zod'
export const equations = z.array(
  z.strictObject({
    index: z.int().positive(),
    offset: z.int().nonnegative(),
    expression: z.string().min(1).max(2000),
    mathStyle: z.enum(['inline', 'display']),
  }),
)

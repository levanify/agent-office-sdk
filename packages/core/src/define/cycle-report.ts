import { z } from 'zod'
export const iteration = z
  .strictObject({
    state: z.enum(['converged', 'limit']),
    rounds: z.int().min(1).max(32767),
    residual: z.number().nonnegative().optional(),
  })
  .optional()
  .describe(
    'Observed circular calculation, actual rounds and largest final absolute change when finite. Limit means the stopping threshold was not satisfied.',
  )

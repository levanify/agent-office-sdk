import { z } from 'zod'
import { giving, word } from './action.ts'
export const iteration = giving({
  state: word(['converged', 'limit']),
  rounds: z.int().min(1).max(32767),
  residual: z.number().nonnegative().optional(),
})
  .optional()
  .describe(
    'Observed circular calculation, actual rounds and largest final absolute change when finite. Limit means the stopping threshold was not satisfied.',
  )

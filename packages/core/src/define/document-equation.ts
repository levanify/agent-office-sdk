import { z } from 'zod'
import { giving, word } from './action.ts'
export const equations = z.array(
  giving({
    index: z.int().positive(),
    offset: z.int().nonnegative(),
    expression: z.string().min(1).max(2000),
    mathStyle: word(['inline', 'display']),
  }),
)

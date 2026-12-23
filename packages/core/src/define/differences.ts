import { z } from 'zod'
import { giving, word } from './action.ts'
import { cell } from './fields.ts'

export const differences = z
  .array(
    giving({
      category: z.string().optional(),
      detail: z.string().optional(),
      location: z.string().optional(),
      place: z.string(),
      change: word(['inserted', 'removed', 'moved', 'changed']).optional(),
      left: z.string().optional().describe('With comparedWith, the place in the first document'),
      right: z.string().optional().describe('With comparedWith, the place in the second document'),
      uncertain: z.boolean().optional().describe('This could also belong to another place with the same words'),
      before: cell.optional(),
      after: cell.optional(),
      textBefore: z.string().optional(),
      textAfter: z.string().optional(),
    }),
  )
  .optional()

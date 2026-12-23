import { z } from 'zod'
import { At } from './targets.ts'

export const WordsToReplace = z.strictObject({
  find: z.string().min(1).max(10_000),
  replacement: z.string().max(100_000),
  in: z.array(At).min(1).max(500).optional().describe('Slides. Left out means the whole deck'),
  matchCase: z.boolean().default(true),
  wholeWords: z.boolean().default(false),
  includeNotes: z.boolean().optional(),
  linksMayGo: z.boolean().optional(),
})

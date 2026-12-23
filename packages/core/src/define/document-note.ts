import { z } from 'zod'
import { giving, word } from './action.ts'
export const documentNote = giving({
  kind: word(['footnote', 'endnote']),
  placement: word(['section', 'document']).optional(),
  section: z.int().positive(),
  reference: z.string().min(1),
  offset: z.int().nonnegative(),
  format: z.string(),
  start: z.int().positive(),
  restart: z.string(),
  label: z.string().optional(),
})

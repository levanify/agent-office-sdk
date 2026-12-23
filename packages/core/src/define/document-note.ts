import { z } from 'zod'
export const documentNote = z.strictObject({
  kind: z.enum(['footnote', 'endnote']),
  placement: z.enum(['section', 'document']).optional(),
  section: z.int().positive(),
  reference: z.string().min(1),
  offset: z.int().nonnegative(),
  format: z.string(),
  start: z.int().positive(),
  restart: z.string(),
  label: z.string().optional(),
})

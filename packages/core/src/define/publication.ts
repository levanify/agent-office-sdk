import { z } from 'zod'

const key = z.string().regex(/^[A-Za-z0-9_-]{1,40}$/)
const words = z
  .string()
  .trim()
  .min(1)
  .max(500)
  .regex(/^[^\p{Cc}]+$/u)
export const publication = z.strictObject({
  key,
  author: words,
  title: words,
  year: z.int().min(1).max(9999),
  url: z
    .url({ protocol: /^https?$/ })
    .max(2000)
    .optional(),
  style: z.enum(['author-year', 'key']),
})
const entry = z.union([publication, z.strictObject({ key, legacy: z.literal(true) })])
export type Publication = Readonly<z.output<typeof publication>>
export type PublicationEntry = Readonly<z.output<typeof entry>>
export const publicationFields = {
  citations: z.array(key).optional().describe('Publication keys cited by this paragraph, in reading order'),
  publications: z
    .array(entry)
    .optional()
    .describe('Managed bibliography records in this paragraph. A legacy key needs full details before reuse.'),
}

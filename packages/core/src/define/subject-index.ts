import { z } from 'zod'
const level = z
  .string()
  .trim()
  .min(1)
  .max(80)
  .regex(/^[^"\\:\p{Cc}]+$/u)
export const subjectLevels: z.ZodType<readonly string[], readonly string[]> = z.array(level).min(1).max(3)
export const sortLanguage = z.enum(['en', 'de', 'sv'])
const name = z.string().regex(/^_Idx\w{1,32}$/)
export const subjectFields = {
  subjectMarks: z
    .array(z.strictObject({ levels: subjectLevels, name }))
    .min(1)
    .max(1000)
    .optional()
    .describe('Marked subjects on this paragraph. Use the paragraph ID and levels to remove a mark.'),
  subjectCollation: sortLanguage.optional().describe('Sort order on the subject index heading'),
  subjectEntry: z
    .strictObject({ label: z.string(), destinations: z.array(name).min(1).max(1000) })
    .optional()
    .describe('Subject path and the ordered names of the linked marks'),
}

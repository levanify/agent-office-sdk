import { z } from 'zod'
import { giving, word } from './action.ts'
const level = z
  .string()
  .trim()
  .min(1)
  .max(80)
  .regex(/^[^"\\:\p{Cc}]+$/u)
export const subjectLevels: z.ZodType<readonly string[], readonly string[]> = z.array(level).min(1).max(3)
const languages = ['en', 'de', 'sv'] as const
export const sortLanguage = z.enum(languages)
const name = z.string().regex(/^_Idx\w{1,32}$/)
export const subjectFields = {
  subjectMarks: z
    .array(giving({ levels: subjectLevels, name }))
    .min(1)
    .max(1000)
    .optional()
    .describe('Marked subjects on this paragraph. Use the paragraph ID and levels to remove a mark.'),
  subjectCollation: word(languages).optional().describe('Sort order on the subject index heading'),
  subjectEntry: giving({ label: z.string(), destinations: z.array(name).min(1).max(1000) })
    .optional()
    .describe('Subject path and the ordered names of the linked marks'),
}

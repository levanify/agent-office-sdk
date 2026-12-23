import { z } from 'zod'
import { giving, taking } from './action.ts'
import { id, version } from './fields.ts'

const name = z
  .string()
  .regex(/^[A-Za-z0-9][A-Za-z0-9 _-]{0,63}$/)
  .describe('File name without an extension or path.')
const reference = z.string().regex(/^[1-9][0-9]{0,4} 0 R$/)
const pages = z
  .array(reference)
  .min(1)
  .max(512)
  .readonly()
  .describe('Distinct page IDs from pdf.pages in output order.')
const source = taking({ id, revision: version, pages: pages.optional() })
export const pdfJob = z
  .discriminatedUnion('action', [
    taking({
      action: z.literal('pdf.combine'),
      name,
      revision: version,
      pages: pages.optional(),
      files: z.array(source).min(1).max(7).readonly(),
    }),
    taking({
      action: z.literal('pdf.split'),
      name,
      revision: version,
      output: z.enum(['pdf', 'zip']),
      partitions: z.array(taking({ name, pages })).min(1).max(16).readonly(),
    }),
  ])
  .describe(
    'Preview, may change. Works only where the server has PDF editing. PDF only. Editor access and current revisions required on all sources. Combine this PDF followed by files, or split into one PDF or a ZIP of disjoint partitions.',
  )
export const pdfOutput = z
  .array(
    giving({
      name: z.string(),
      pages: z
        .array(giving({ id, revision: version, page: reference }))
        .min(1)
        .max(512)
        .readonly(),
      omitted: z.int().nonnegative().describe('Links removed because their destination is outside this output.'),
    }),
  )
  .min(1)
  .max(16)
  .readonly()
  .describe('Preview, may change. The PDF files that a pdfJob made.')

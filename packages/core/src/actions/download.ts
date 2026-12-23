import { mergeJob } from '../define/merge-job.ts'
import { pdfJob } from '../define/pdf-job.ts'
import { delimitedOutput } from '../define/delimited.ts'
import { z } from 'zod'
import { reads, taking } from '../define/action.ts'
import { basis, id, page, version } from '../define/fields.ts'
import { downloadReply } from '../define/download-reply.ts'

const slideOutput = taking({
  layout: z
    .enum(['slides', 'handouts', 'handouts2', 'handouts3', 'handouts4', 'handouts6', 'handouts9', 'notes'])
    .optional()
    .describe('PDF layout. Speaker notes require editor access.'),
  includeHidden: z.boolean().optional().describe('Include hidden slides. Otherwise only visible slides print.'),
  numbers: z
    .array(z.int().positive())
    .min(1)
    .max(500)
    .optional()
    .describe('One-based slide numbers in print order, without duplicates. Omit for all.'),
  background: z
    .string()
    .regex(/^#[0-9a-fA-F]{6}$/)
    .optional()
    .describe('Replace the slide background with this solid colour.'),
})
export type SlideOutput = z.output<typeof slideOutput>

export const download = reads({
  role: 'viewer',
  does: 'Get a link to the Office file, a PDF, a picture, a CSV, a TSV, an ODS, XLS or XLSB copy of a spreadsheet, or a DOC, ODT, RTF or HTML copy of a document',
  order: 'as it stands in the file',
  roles: {
    olderVersion: 'editor',
    original: 'editor',
    draft: 'editor',
    speakerNotes: 'editor',
    pdfJob: 'editor',
    mergeJob: 'editor',
  },
  input: taking({
    delimited: delimitedOutput
      .optional()
      .describe(
        'Spreadsheet CSV or TSV only. Choose the encoding and number convention. The format sets the separator.',
      ),
    id,
    pdfJob: pdfJob.optional(),
    mergeJob: mergeJob.optional(),
    slides: slideOutput
      .optional()
      .describe('Deck only. PDF or a ZIP of up to 32 PNG or JPEG files. Use place instead for a single image.'),
    format: z
      .enum([
        'office',
        'pdf',
        'png',
        'jpeg',
        'csv',
        'tsv',
        'ods',
        'xls',
        'xlsb',
        'doc',
        'odt',
        'rtf',
        'html',
        'original',
        'records',
      ])
      .describe(
        'Use ODS for a whole spreadsheet. Use XLS or XLSB for a whole spreadsheet or put a worksheet name in place. Use DOC, ODT, RTF or HTML for a whole document. Check conversion notes for unsupported features.',
      ),
    place: z
      .string()
      .max(2_000)
      .optional()
      .describe('One part of the file. A document PDF also takes pages in the order wanted, such as "pages 2-4, 6".'),
    width: z
      .int()
      .min(64)
      .max(7680)
      .optional()
      .describe('PNG or JPEG width in pixels. Height follows the page proportions.'),
    numbersOnly: z.boolean().default(false),
    toRefresh: z.boolean().default(false).describe('Only a person can ask for this, on our own page'),
    revision: version.optional(),
    draft: id.optional().describe('This draft instead of the file. "(draft)" stands in the name of what you get'),
    ...page,
    ...basis,
  }),
  reply: downloadReply,
})

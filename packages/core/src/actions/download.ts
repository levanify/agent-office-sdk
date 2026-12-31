import { mergeJob } from '../define/merge-job.ts'
import { pdfJob } from '../define/pdf-job.ts'
import { delimitedOutput } from '../define/delimited.ts'
import { Schema } from 'effect'
import { byDefault } from '../define/by-default.ts'
import { reads, taking } from '../define/action.ts'
import { basis, id, page, version } from '../define/fields.ts'
import { downloadReply } from '../define/download-reply.ts'

const slideOutput = taking({
  layout: Schema.optional(
    Schema.Literals([
      'slides',
      'handouts',
      'handouts2',
      'handouts3',
      'handouts4',
      'handouts6',
      'handouts9',
      'notes',
    ]).annotate({ description: 'PDF layout. Speaker notes require editor access.' }),
  ),
  includeHidden: Schema.optional(
    Schema.Boolean.annotate({ description: 'Include hidden slides. Otherwise only visible slides print.' }),
  ),
  numbers: Schema.optional(
    Schema.Array(Schema.Int.check(Schema.isGreaterThan(0)))
      .check(Schema.isMinLength(1), Schema.isMaxLength(500))
      .annotate({ description: 'One-based slide numbers in print order, without duplicates. Omit for all.' }),
  ),
  background: Schema.optional(
    Schema.String.check(Schema.isPattern(/^#[0-9a-fA-F]{6}$/)).annotate({
      description: 'Replace the slide background with this solid colour.',
    }),
  ),
})
export type SlideOutput = typeof slideOutput.Type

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
    delimited: Schema.optional(
      delimitedOutput.annotate({
        description:
          'Spreadsheet CSV or TSV only. Choose the encoding and number convention. The format sets the separator.',
      }),
    ),
    id,
    pdfJob: Schema.optional(pdfJob),
    mergeJob: Schema.optional(mergeJob),
    slides: Schema.optional(
      slideOutput.annotate({
        description: 'Deck only. PDF or a ZIP of up to 32 PNG or JPEG files. Use place instead for a single image.',
      }),
    ),
    format: Schema.Literals([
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
    ]).annotate({
      description:
        'Use ODS for a whole spreadsheet. Use XLS or XLSB for a whole spreadsheet or put a worksheet name in place. Use DOC, ODT, RTF or HTML for a whole document. Check conversion notes for unsupported features.',
    }),
    place: Schema.optional(
      Schema.String.check(Schema.isMaxLength(2_000)).annotate({
        description:
          'One part of the file. A document PDF also takes pages in the order wanted, such as "pages 2-4, 6".',
      }),
    ),
    width: Schema.optional(
      Schema.Int.check(Schema.isGreaterThanOrEqualTo(64), Schema.isLessThanOrEqualTo(7680)).annotate({
        description: 'PNG or JPEG width in pixels. Height follows the page proportions.',
      }),
    ),
    numbersOnly: byDefault(Schema.Boolean, false),
    toRefresh: byDefault(Schema.Boolean, false).annotate({
      description: 'Only a person can ask for this, on our own page',
    }),
    revision: Schema.optional(version),
    draft: Schema.optional(
      id.annotate({ description: 'This draft instead of the file. "(draft)" stands in the name of what you get' }),
    ),
    ...page,
    ...basis,
  }),
  reply: downloadReply,
})

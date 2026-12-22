import { Amount, defineEdit, isRefusal, placeFrom, record, refuse, UserText } from '@office/core'
import { z } from 'zod'
import { At, noPlace, signed, Words } from '../../changing/margin-asks.ts'
import { Source, SourceId, type HasMargin, type WritesMargin } from '../../model/margin.ts'
import { marginUndo } from './put-margin-back.ts'

export const citeSource = defineEdit<HasMargin, WritesMargin>()({
  name: 'citeSource',
  version: 1,
  role: 'editor',
  says: 'Cite a file page, URL or reason for a value or claim.',
  input: z.strictObject({
    at: At,
    upload: z
      .string()
      .min(1)
      .max(200)
      .optional()
      .describe('The ID of a file that was uploaded, or of another file here'),
    page: z.int().min(1).max(100_000).optional(),
    web: z
      .url({ protocol: /^https?$/ })
      .max(2_000)
      .optional()
      .describe('We keep the address and the day, and never open it. A page can change, so send its words in "quote"'),
    note: Words.optional().describe('Why this number, when nothing can be cited'),
    quote: z.string().trim().min(1).max(2_000).optional().describe('The words or the number as the source has them'),
  }),
  stored: record({ source: Source }),
  refuses: ['deleted'],
  resolve: (file, { at, upload, page, web, note, quote }, context) => {
    const anchor = file.anchorFor(at),
      who = signed(context)
    if (anchor === undefined) return noPlace(at)
    if (isRefusal(who)) return who
    if (upload === undefined && web === undefined && note === undefined)
      return refuse('invalid', 'Name a file, a web address, or a note that says why')
    if (page !== undefined && upload === undefined)
      return refuse('invalid', 'A page belongs to a file. Name the file too')
    return {
      source: Source.parse({
        id: SourceId.parse(`o_${context.ids.next()}`),
        at: anchor,
        by: who.by,
        when: who.when,
        ...(upload === undefined ? {} : { upload: UserText.parse(upload) }),
        ...(page === undefined ? {} : { page: Amount.parse(page) }),
        ...(web === undefined ? {} : { web: UserText.parse(web) }),
        ...(note === undefined ? {} : { note: UserText.parse(note) }),
        ...(quote === undefined ? {} : { quote: UserText.parse(quote) }),
      }),
    }
  },
  check: (file, { source }) =>
    file.addressOf(source.at) === undefined
      ? refuse('deleted', 'That place is not there any more. Read the file again')
      : undefined,
  touches: (_file, { source }) => [
    { writes: placeFrom(`sources/${source.id}`), what: 'content' },
    { uses: placeFrom(source.at), what: 'content' },
    { uses: placeFrom(source.at), what: 'existence' },
  ],
  apply: (file, { source }) => marginUndo(file, { sources: [{ id: source.id, to: source }] }),
  example: { at: 'Revenue!B9', web: 'https://example.com/report', quote: '60' },
})

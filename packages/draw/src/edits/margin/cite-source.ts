import { taking, address, Amount, defineEdit, isRefusal, placeFrom, record, refuse, UserText } from '@office/core'
import { Schema } from 'effect'
import { At, noPlace, signed, Words } from '../../changing/margin-asks.ts'
import { Source, SourceId, type HasMargin, type WritesMargin } from '../../model/margin.ts'
import { marginUndo } from './put-margin-back.ts'

export const citeSource = defineEdit<HasMargin, WritesMargin>()({
  name: 'citeSource',
  version: 1,
  role: 'editor',
  says: 'Cite a file page, URL or reason for a value or claim.',
  input: taking({
    at: At,
    upload: Schema.optional(
      Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(200)).annotate({
        description: 'The ID of a file that was uploaded, or of another file here',
      }),
    ),
    page: Schema.optional(Schema.Int.check(Schema.isGreaterThanOrEqualTo(1), Schema.isLessThanOrEqualTo(100_000))),
    web: Schema.optional(
      address('https?')
        .check(Schema.isMaxLength(2_000))
        .annotate({ description: 'Stores URL and date without opening. Send page text in quote as pages may change.' }),
    ),
    note: Schema.optional(Words.annotate({ description: 'Why this number, when nothing can be cited' })),
    quote: Schema.optional(
      Schema.Trim.check(Schema.isMinLength(1), Schema.isMaxLength(2_000)).annotate({
        description: 'The words or the number as the source has them',
      }),
    ),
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
      source: Schema.decodeUnknownSync(Source)({
        id: Schema.decodeUnknownSync(SourceId)(`o_${context.ids.next()}`),
        at: anchor,
        by: who.by,
        when: who.when,
        ...(upload === undefined ? {} : { upload: Schema.decodeUnknownSync(UserText)(upload) }),
        ...(page === undefined ? {} : { page: Schema.decodeUnknownSync(Amount)(page) }),
        ...(web === undefined ? {} : { web: Schema.decodeUnknownSync(UserText)(web) }),
        ...(note === undefined ? {} : { note: Schema.decodeUnknownSync(UserText)(note) }),
        ...(quote === undefined ? {} : { quote: Schema.decodeUnknownSync(UserText)(quote) }),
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

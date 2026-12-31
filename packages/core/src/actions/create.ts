import { delimitedInput } from '../define/delimited.ts'
import { Schema } from 'effect'
import { taking, writes } from '../define/action.ts'
import { basis, callId, id, version } from '../define/fields.ts'
import { kinds } from '../define/file-formats.ts'
import { createReply } from '../define/create-reply.ts'

export const create = writes({
  role: 'editor',
  does: 'Make a spreadsheet, deck, document or folder',
  input: taking({
    delimited: Schema.optional(
      delimitedInput.annotate({
        description:
          'Spreadsheet upload only. Choose the separator, encoding and number convention for CSV or TSV. Omit for automatic detection.',
      }),
    ),
    type: Schema.Literals(kinds),
    title: Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(255)),
    in: Schema.optional(
      Schema.String.check(Schema.isMaxLength(2_000)).annotate({
        description: 'A workspace or folder, by ID or by path',
      }),
    ),
    from: Schema.optional(
      Schema.String.check(Schema.isMaxLength(200)).annotate({
        description:
          'An upload, or a file to copy. An upload that was downloaded here and changed in Excel, PowerPoint or Word becomes a draft of the file it came from',
      }),
    ),
    comparedWith: Schema.optional(
      id.annotate({
        description:
          'Makes a document that shows how this second document differs from the one in "from", as tracked changes. Accept all for the second, or reject all for the first',
      }),
    ),
    cameFrom: Schema.optional(
      taking({
        id,
        revision: version,
        copy: Schema.optional(Schema.Literals(['full', 'clean', 'numbers', 'refresh'])),
      }).annotate({
        description: 'Which file and version the upload was downloaded from, if the other program removed our mark',
      }),
    ),
    asNew: Schema.optional(
      Schema.Boolean.annotate({ description: 'Make a new file of the upload, wherever it came from' }),
    ),
    changeId: callId,
    ...basis,
  }),
  reply: createReply,
})

import { delimitedInput } from '../define/delimited.ts'
import { boardPages } from '../define/board-pages.ts'
import { z } from 'zod'
import { taking, writes } from '../define/action.ts'
import { basis, callId, id, version } from '../define/fields.ts'
import { kinds } from '../define/file-formats.ts'
import { createReply } from '../define/create-reply.ts'

export const create = writes({
  role: 'editor',
  does: 'Make a spreadsheet, deck, document or folder',
  input: taking({
    delimited: delimitedInput
      .optional()
      .describe(
        'Spreadsheet upload only. Choose the separator, encoding and number convention for CSV or TSV. Omit for automatic detection.',
      ),
    type: z.enum(kinds),
    title: z.string().min(1).max(255),
    in: z.string().max(2_000).optional().describe('A workspace or folder, by ID or by path'),
    from: z
      .string()
      .max(200)
      .optional()
      .describe(
        'An upload, or a file to copy. An upload that was downloaded here and changed in Excel, PowerPoint or Word becomes a draft of the file it came from',
      ),
    comparedWith: id
      .optional()
      .describe(
        'Makes a document that shows how this second document differs from the one in "from", as tracked changes. Accept all for the second, or reject all for the first',
      ),
    cameFrom: z
      .strictObject({ id, revision: version, copy: z.enum(['full', 'clean', 'numbers', 'refresh']).optional() })
      .optional()
      .describe('Which file and version the upload was downloaded from, if the other program removed our mark'),
    asNew: z.boolean().optional().describe('Make a new file of the upload, wherever it came from'),
    changeId: callId,
    ...basis,
    boardPages: boardPages
      .optional()
      .describe(
        'board.importPages creates a Board from your completed PDF or PPTX uploads. Use from for the first file and supply ordered page placements.',
      ),
    boardTemplate: z
      .strictObject({ tags: z.array(z.string().trim().min(1).max(64)).max(32) })
      .optional()
      .describe(
        'For a Board copy only, publish a private read-only template. Use its file ID as from to make a fresh editable Board.',
      ),
  }),
  reply: createReply,
})

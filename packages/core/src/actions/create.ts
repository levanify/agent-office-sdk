import { delimitedInput } from '../define/delimited.ts'
import { boardPages } from '../define/board-pages.ts'
import { z } from 'zod'
import { forms, giving, taking, word, writes } from '../define/action.ts'
import { answer, basis, callId, id, taken, type, version } from '../define/fields.ts'
import { kinds } from '../define/file-formats.ts'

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
  reply: giving({
    status: word(['done', 'waiting_for_approval']).describe(
      'A person has to say yes first if the copy would show someone content that they cannot open today',
    ),
    approvalUrl: z.string().optional(),
    ...taken,
    id: id.optional(),
    type,
    revision: z.int().optional(),
    in: id,
    url: z.string().optional(),
    existed: z.boolean(),
    draft: id
      .optional()
      .describe('What was changed in the other program, as a draft. Nothing is in the file until you merge it'),
    reviewUrl: z.string().optional(),
    notes: z.array(z.string()).max(100).optional().describe('What we could not read exactly, or left out'),
    ...answer,
  }).meta(
    forms('status', { done: ['change', 'id', 'revision', 'url'], waiting_for_approval: ['approvalUrl'] }, [
      'draft?',
      'reviewUrl?',
      'notes?',
    ]),
  ),
})

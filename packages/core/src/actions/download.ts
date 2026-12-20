import { z } from 'zod'
import { forms, giving, reads, taking, word } from '../define/action.ts'
import { answer, basis, id, next, page, staleNumbers, version } from '../define/fields.ts'

export const download = reads({
  role: 'viewer',
  does: 'Get a link to the Office file, a PDF, a picture or a CSV',
  order: 'as it stands in the file',
  roles: { olderVersion: 'editor', original: 'editor', draft: 'editor' },
  input: taking({ id, format: z.enum(['office', 'pdf', 'png', 'jpeg', 'csv', 'original']), place: z.string().max(2_000).optional(), width: z.int().min(64).max(7680).optional().describe('PNG or JPEG width in pixels. Height follows the page proportions.'), numbersOnly: z.boolean().default(false), toRefresh: z.boolean().default(false).describe('Only a person can ask for this, on our own page'), revision: version.optional(), draft: id.optional().describe('This draft instead of the file. "(draft)" stands in the name of what you get'), ...page, ...basis }),
  reply: giving({
    status: word(['ready', 'waiting_for_approval']), url: z.string().optional(), expires: z.string().optional(), approvalUrl: z.string().optional(),
    copy: word(['full', 'clean', 'numbers', 'refresh']).optional(), revision: z.int().optional(), draft: id.optional().describe('It is this draft, and not the file. Say so to whoever gets it'),
    warningCount: z.int().optional().describe('Total warnings on this copy across all pages'), confirmableCount: z.int().optional().describe('Number of old inputs eligible for confirmation'),
    notCurrent: z.optional(staleNumbers.notCurrent), notCheckable: staleNumbers.notCheckable,
    listUrl: z.string().optional().describe('All numbers in it that are not current, as a second file. It belongs to the first one, so give both'),
    notExact: z.array(z.string()).max(200).optional().describe('What a PDF or a picture shows only approximately. Say so to whoever gets it'),
    notes: z.array(z.string()).max(10).optional(),
    next, ...answer,
  }).meta(forms('status', { ready: ['url', 'expires', 'copy', 'revision', 'notCurrent', 'warningCount?', 'confirmableCount?', 'draft?', 'notCheckable?', 'listUrl?', 'notExact?', 'notes?', 'next?'], waiting_for_approval: ['approvalUrl'] })),
})

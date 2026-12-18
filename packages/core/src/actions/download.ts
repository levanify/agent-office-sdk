import { z } from 'zod'
import { forms, giving, reads, taking, word } from '../define/action.ts'
import { answer, basis, id, next, page, plain, version } from '../define/fields.ts'

export const download = reads({
  role: 'viewer',
  does: 'Get a link to the Office file, a PDF, a picture or a CSV',
  order: 'as it stands in the file',
  roles: { olderVersion: 'editor', original: 'editor' },
  input: taking({ id, format: z.enum(['office', 'pdf', 'png', 'csv', 'original']), place: z.string().max(2_000).optional(), numbersOnly: z.boolean().default(false), revision: version.optional(), ...page, ...basis }),
  reply: giving({
    status: word(['ready', 'waiting_for_approval']), url: z.string().optional(), expires: z.string().optional(), approvalUrl: z.string().optional(),
    copy: word(['full', 'clean', 'numbers']), revision: z.int(),
    notCurrent: z.array(giving({ place: z.string(), state: word(['may_be_old', 'out_of_date', 'missing']), lastKnown: plain.optional() })).describe('Numbers in it that are old or missing'),
    next, ...answer,
  }).meta(forms('status', { ready: ['url', 'expires'], waiting_for_approval: ['approvalUrl'] })),
})

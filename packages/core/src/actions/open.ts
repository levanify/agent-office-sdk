import { z } from 'zod'
import { giving, reads, taking } from '../define/action.ts'
import { answer, basis, id } from '../define/fields.ts'

export const open = reads({
  role: 'viewer',
  does: 'Show a file beside the conversation',
  input: taking({ id, place: z.string().max(2_000).optional(), draft: id.optional().describe('Show this draft of the file, with what it changes'), ...basis }),
  reply: giving({ url: z.string(), draft: id.optional().describe('What it shows is this draft, and not the file'), place: z.string().optional().describe('Where it opens, when you named no place: what this request changed last'), ...answer }),
})

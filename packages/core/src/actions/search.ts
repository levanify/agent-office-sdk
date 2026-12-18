import { z } from 'zod'
import { giving, reads, taking } from '../define/action.ts'
import { answer, basis, id, kinds, lately, next, page, type } from '../define/fields.ts'

export const search = reads({
  role: 'viewer',
  does: 'Find places across everything you may see. Without a query, it lists workspaces and files',
  order: 'best match first',
  input: taking({ query: z.string().max(1_000).optional(), where: id.optional(), type: z.enum(kinds).optional(), ...page, ...basis }),
  reply: giving({ results: z.array(giving({ id, type, title: z.string(), place: z.string().optional(), text: z.string().optional(), notCurrent: z.int().optional().describe('How many linked numbers of this file are not what their source says now, or have not been compared yet. The text shows them as they are in the file'), ...lately })), next, ...answer }),
})

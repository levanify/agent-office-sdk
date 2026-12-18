import { z } from 'zod'
import { giving, reads, taking } from '../define/action.ts'
import { answer, basis, id } from '../define/fields.ts'

export const open = reads({
  role: 'viewer',
  does: 'Show a file beside the conversation',
  input: taking({ id, place: z.string().max(2_000).optional(), ...basis }),
  reply: giving({ url: z.string(), ...answer }),
})

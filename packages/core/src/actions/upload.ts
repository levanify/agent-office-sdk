import { z } from 'zod'
import { giving, taking, writes } from '../define/action.ts'
import { answer, basis, callId, id } from '../define/fields.ts'

export const upload = writes({
  role: 'editor',
  does: 'Get an address to send a file to',
  input: taking({ name: z.string().min(1).max(255), size: z.int().min(1), in: z.string().max(2_000).optional(), changeId: callId, ...basis }),
  reply: giving({ uploadId: id, url: z.string().optional(), expires: z.string().optional(), arrived: z.boolean(), ...answer }),
})

import { z } from 'zod'
import { taking, writes } from '../define/action.ts'
import { answered, basis, callId, id } from '../define/fields.ts'

export const restore = writes({
  role: 'editor',
  does: 'Go back to an old version, or bring something back from the bin',
  input: taking({ id, revision: z.int().optional(), baseRevision: z.int(), changeId: callId, ...basis }),
  reply: answered,
})
